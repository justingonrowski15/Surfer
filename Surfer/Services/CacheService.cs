using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using Surfer.ViewModels;

namespace Surfer.Services;

/// <summary>
/// Service for caching application data by type. Each type has its own file so the app
/// can load from cache only for types that are cached and fetch from DB only for missing types.
/// Cache directory: localsettings folder in the application directory (same as ConfigService.LocalSettingsPath).
/// </summary>
public static class CacheService
{
    /// <summary>Cache type keys. Each has its own file: surfer_cache_{key}.json</summary>
    public static class CacheType
    {
        public const string Categories = "Categories";
        public const string Songs = "Songs";
        public const string SongDetails = "SongDetails";
        public const string JingleCategories = "JingleCategories";
        public const string Jingles = "Jingles";
        public const string CLXCategories = "CLXCategories";
        public const string CLXItems = "CLXItems";
        public const string VoiceCategories = "VoiceCategories";
        public const string VoiceItems = "VoiceItems";
        public const string WavFolders = "WavFolders";
    }

    /// <summary>All cache types used for preload / main screen. Used to decide if we can skip the processing screen.</summary>
    public static readonly string[] PreloadCacheTypes = { CacheType.Categories, CacheType.Songs };

    private static string CacheDirectory => ConfigService.LocalSettingsPath;

    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = false,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        IncludeFields = true,
        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull
    };

    private static readonly object _lockObject = new();

    static CacheService()
    {
        try
        {
            if (!Directory.Exists(CacheDirectory))
                Directory.CreateDirectory(CacheDirectory);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CACHE", $"Failed to create cache directory: {ex.Message}");
        }
    }

    /// <summary>Path for a given cache type.</summary>
    public static string GetCacheFilePath(string type)
    {
        return Path.Combine(CacheDirectory, $"surfer_cache_{type}.json");
    }

    /// <summary>True if a cache file exists for the given type.</summary>
    public static bool CacheExists(string type)
    {
        return File.Exists(GetCacheFilePath(type));
    }

    /// <summary>True if all preload types (Categories, Songs) are cached so we can skip the processing screen.</summary>
    public static bool CacheExists()
    {
        return PreloadCacheTypes.All(CacheExists);
    }

    /// <summary>Get all cache types that currently have a file.</summary>
    public static IReadOnlyList<string> GetExistingCacheTypes()
    {
        lock (_lockObject)
        {
            var list = new List<string>();
            foreach (var type in new[] { CacheType.Categories, CacheType.Songs, CacheType.SongDetails, CacheType.JingleCategories, CacheType.Jingles, CacheType.CLXCategories, CacheType.CLXItems, CacheType.VoiceCategories, CacheType.VoiceItems, CacheType.WavFolders })
            {
                if (File.Exists(GetCacheFilePath(type)))
                    list.Add(type);
            }
            return list;
        }
    }

    /// <summary>Save data for a single cache type.</summary>
    public static async Task SaveCacheAsync<T>(string type, T data, CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrEmpty(type) || data == null) return;

        lock (_lockObject)
        {
            try
            {
                var path = GetCacheFilePath(type);
                var json = JsonSerializer.Serialize(data, JsonOptions);
                File.WriteAllText(path, json);
            }
            catch (Exception ex)
            {
                SoundBrowserErrorLog.ErrorLogWrite("CACHE", $"Failed to save cache {type}: {ex.Message}");
            }
        }

        await Task.CompletedTask;
    }

    /// <summary>Load data for a single cache type. Returns null if file missing or invalid.</summary>
    public static async Task<T?> LoadCacheAsync<T>(string type, CancellationToken cancellationToken = default)
    {
        return await Task.Run(() =>
        {
            lock (_lockObject)
            {
                try
                {
                    var path = GetCacheFilePath(type);
                    if (!File.Exists(path)) return default;

                    var json = File.ReadAllText(path);
                    if (string.IsNullOrWhiteSpace(json)) return default;

                    return JsonSerializer.Deserialize<T>(json, JsonOptions);
                }
                catch (Exception ex)
                {
                    SoundBrowserErrorLog.ErrorLogWrite("CACHE", $"Failed to load cache {type}: {ex.Message}");
                    return default;
                }
            }
        }, cancellationToken);
    }

    /// <summary>Clear a single cache type.</summary>
    public static void ClearCache(string type)
    {
        lock (_lockObject)
        {
            try
            {
                var path = GetCacheFilePath(type);
                if (File.Exists(path)) File.Delete(path);
            }
            catch (Exception ex)
            {
                SoundBrowserErrorLog.ErrorLogWrite("CACHE", $"Failed to clear cache {type}: {ex.Message}");
            }
        }
    }

    /// <summary>Clear all cache files.</summary>
    public static void ClearCache()
    {
        foreach (var type in new[] { CacheType.Categories, CacheType.Songs, CacheType.SongDetails, CacheType.JingleCategories, CacheType.Jingles, CacheType.CLXCategories, CacheType.CLXItems, CacheType.VoiceCategories, CacheType.VoiceItems, CacheType.WavFolders })
            ClearCache(type);
    }

    #region Legacy / composite helpers (for SaveCacheBeforeExit and CacheSyncService)

    /// <summary>Cache data structure for saving multiple types at once (e.g. on exit).</summary>
    public class CacheData
    {
        public DateTime CacheTimestamp { get; set; }
        public List<CategoryItem> Categories { get; set; } = new();
        public List<SongItem> Songs { get; set; } = new();
        public List<JingleCategoryItem> JingleCategories { get; set; } = new();
        public List<JingleItem> Jingles { get; set; } = new();
        public List<CLXCategoryItem> CLXCategories { get; set; } = new();
        public List<CLXItem> CLXItems { get; set; } = new();
        public List<VoiceCategoryItem> VoiceCategories { get; set; } = new();
        public List<VoiceItem> VoiceItems { get; set; } = new();
        public List<WavFolderItem> WavFolders { get; set; } = new();
        public Dictionary<long, SongDetailDto> SongDetails { get; set; } = new();
    }

    /// <summary>Load all cached data into one object (for LoadFromCacheOnly or legacy). Returns null if nothing useful cached.</summary>
    public static async Task<CacheData?> LoadCacheAsync(CancellationToken cancellationToken = default)
    {
        var data = new CacheData { CacheTimestamp = DateTime.UtcNow };
        var any = false;

        var cat = await LoadCacheAsync<List<CategoryItem>>(CacheType.Categories, cancellationToken);
        if (cat != null && cat.Count > 0) { data.Categories = cat; any = true; }

        var songs = await LoadCacheAsync<List<SongItem>>(CacheType.Songs, cancellationToken);
        if (songs != null && songs.Count > 0) { data.Songs = songs; any = true; }

        var details = await LoadCacheAsync<Dictionary<long, SongDetailDto>>(CacheType.SongDetails, cancellationToken);
        if (details != null && details.Count > 0) { data.SongDetails = details; any = true; }

        var jCat = await LoadCacheAsync<List<JingleCategoryItem>>(CacheType.JingleCategories, cancellationToken);
        if (jCat != null) data.JingleCategories = jCat;
        var jing = await LoadCacheAsync<List<JingleItem>>(CacheType.Jingles, cancellationToken);
        if (jing != null) data.Jingles = jing;
        var clxCat = await LoadCacheAsync<List<CLXCategoryItem>>(CacheType.CLXCategories, cancellationToken);
        if (clxCat != null) data.CLXCategories = clxCat;
        var clx = await LoadCacheAsync<List<CLXItem>>(CacheType.CLXItems, cancellationToken);
        if (clx != null) data.CLXItems = clx;
        var vCat = await LoadCacheAsync<List<VoiceCategoryItem>>(CacheType.VoiceCategories, cancellationToken);
        if (vCat != null) data.VoiceCategories = vCat;
        var vItems = await LoadCacheAsync<List<VoiceItem>>(CacheType.VoiceItems, cancellationToken);
        if (vItems != null) data.VoiceItems = vItems;
        var wav = await LoadCacheAsync<List<WavFolderItem>>(CacheType.WavFolders, cancellationToken);
        if (wav != null) data.WavFolders = wav;

        return any ? data : null;
    }

    /// <summary>Save composite cache (e.g. on exit). Writes each type to its own file.</summary>
    public static async Task SaveCacheAsync(CacheData cacheData, CancellationToken cancellationToken = default)
    {
        if (cacheData == null) return;

        cacheData.CacheTimestamp = DateTime.UtcNow;
        await SaveCacheAsync(CacheType.Categories, cacheData.Categories, cancellationToken);
        await SaveCacheAsync(CacheType.Songs, cacheData.Songs, cancellationToken);
        await SaveCacheAsync(CacheType.SongDetails, cacheData.SongDetails, cancellationToken);
        await SaveCacheAsync(CacheType.JingleCategories, cacheData.JingleCategories, cancellationToken);
        await SaveCacheAsync(CacheType.Jingles, cacheData.Jingles, cancellationToken);
        await SaveCacheAsync(CacheType.CLXCategories, cacheData.CLXCategories, cancellationToken);
        await SaveCacheAsync(CacheType.CLXItems, cacheData.CLXItems, cancellationToken);
        await SaveCacheAsync(CacheType.VoiceCategories, cacheData.VoiceCategories, cancellationToken);
        await SaveCacheAsync(CacheType.VoiceItems, cacheData.VoiceItems, cancellationToken);
        await SaveCacheAsync(CacheType.WavFolders, cacheData.WavFolders, cancellationToken);
    }

    #endregion
}
