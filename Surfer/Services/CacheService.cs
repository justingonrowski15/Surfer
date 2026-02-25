using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using Surfer.ViewModels;

namespace Surfer.Services;

/// <summary>Cache disabled. All methods are no-ops. Data is always loaded from database.</summary>
public static class CacheService
{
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

    public static readonly string[] PreloadCacheTypes = { CacheType.Categories, CacheType.Songs };

    public static bool CacheExists(string type) => false;
    public static bool CacheExists() => false;
    public static IReadOnlyList<string> GetExistingCacheTypes() => new List<string>();
    public static Task SaveCacheAsync<T>(string type, T data, CancellationToken cancellationToken = default) => Task.CompletedTask;
    public static Task<T?> LoadCacheAsync<T>(string type, CancellationToken cancellationToken = default) => Task.FromResult<T?>(default);
    public static void ClearCache(string type) { }
    public static void ClearCache() { }

    public class CacheData
    {
        public System.DateTime CacheTimestamp { get; set; }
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

    public static Task<CacheData?> LoadCacheAsync(CancellationToken cancellationToken = default) => Task.FromResult<CacheData?>(null);
    public static Task SaveCacheAsync(CacheData cacheData, CancellationToken cancellationToken = default) => Task.CompletedTask;
}
