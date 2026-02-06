using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using Surfer.Models;

namespace Surfer.Services;

/// <summary>
/// Cached/persistent waveform (pyramid) storage: in-memory cache with optional disk persistence.
/// Key: file path + last write time so cache is invalidated when the file changes.
/// </summary>
public static class WaveformCacheService
{
    private static readonly object Lock = new();
    private static readonly Dictionary<string, CacheEntry> MemoryCache = new(StringComparer.OrdinalIgnoreCase);
    private const int MaxMemoryEntries = 50;
    private static string? _cacheDirectory;

    /// <summary>Directory for persisted waveform cache (under LocalSettingsPath).</summary>
    public static string CacheDirectory => _cacheDirectory ??= GetCacheDirectory();

    private static string GetCacheDirectory()
    {
        var dir = Path.Combine(ConfigService.LocalSettingsPath, "waveformcache");
        try
        {
            if (!Directory.Exists(dir))
                Directory.CreateDirectory(dir);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("WAVEFORM_CACHE", $"Create cache dir: {ex.Message}");
        }
        return dir;
    }

    private static string CacheKey(string filePath, DateTime lastWriteUtc)
    {
        var key = $"{filePath}|{lastWriteUtc:O}";
        var bytes = Encoding.UTF8.GetBytes(key);
        var hash = Convert.ToHexString(SHA256.HashData(bytes)).AsSpan(0, 32);
        return hash.ToString();
    }

    /// <summary>Get cached pyramid for file, or null if missing/invalid. Checks memory then optional disk.</summary>
    public static WaveformPyramid? Get(string filePath)
    {
        if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            return null;

        var lastWrite = File.GetLastWriteTimeUtc(filePath);
        var key = CacheKey(filePath, lastWrite);

        lock (Lock)
        {
            if (MemoryCache.TryGetValue(key, out var entry))
            {
                entry.LastAccessUtc = DateTime.UtcNow;
                return entry.Pyramid;
            }
        }

        var fromDisk = LoadFromDisk(key);
        if (fromDisk != null)
        {
            lock (Lock)
            {
                PruneIfNeeded();
                MemoryCache[key] = new CacheEntry { Pyramid = fromDisk, LastAccessUtc = DateTime.UtcNow, FilePath = filePath };
            }
            return fromDisk;
        }

        return null;
    }

    /// <summary>Store pyramid in memory and optionally persist to disk.</summary>
    public static void Set(string filePath, WaveformPyramid pyramid, bool persistToDisk = true)
    {
        if (string.IsNullOrEmpty(filePath)) return;

        var lastWrite = File.Exists(filePath) ? File.GetLastWriteTimeUtc(filePath) : DateTime.UtcNow;
        var key = CacheKey(filePath, lastWrite);

        lock (Lock)
        {
            PruneIfNeeded();
            MemoryCache[key] = new CacheEntry { Pyramid = pyramid, LastAccessUtc = DateTime.UtcNow, FilePath = filePath };
        }

        if (persistToDisk)
        {
            try
            {
                SaveToDisk(key, filePath, lastWrite, pyramid);
            }
            catch (Exception ex)
            {
                SoundBrowserErrorLog.ErrorLogWrite("WAVEFORM_CACHE", $"SaveToDisk: {ex.Message}");
            }
        }
    }

    /// <summary>Remove cached entry for this file (e.g. after file edit).</summary>
    public static void Invalidate(string filePath)
    {
        if (string.IsNullOrEmpty(filePath)) return;
        lock (Lock)
        {
            var toRemove = MemoryCache
                .Where(kv => kv.Value.FilePath != null && string.Equals(kv.Value.FilePath, filePath, StringComparison.OrdinalIgnoreCase))
                .Select(kv => kv.Key)
                .ToList();
            foreach (var k in toRemove)
                MemoryCache.Remove(k);
        }
        _ = Task.Run(async () =>
        {
            try
            {
                var dir = CacheDirectory;
                foreach (var f in Directory.EnumerateFiles(dir, "*.wfc"))
                {
                    var metaPath = f + ".meta";
                    if (!File.Exists(metaPath)) continue;
                    var meta = await File.ReadAllTextAsync(metaPath, Encoding.UTF8).ConfigureAwait(false);
                    if (meta.StartsWith(filePath + "|", StringComparison.Ordinal))
                    {
                        File.Delete(f);
                        File.Delete(metaPath);
                    }
                }
            }
            catch { /* ignore */ }
        });
    }

    private static void PruneIfNeeded()
    {
        if (MemoryCache.Count <= MaxMemoryEntries) return;
        var ordered = MemoryCache.OrderBy(x => x.Value.LastAccessUtc).ToList();
        var toRemove = ordered.Take(MemoryCache.Count - MaxMemoryEntries).Select(x => x.Key).ToList();
        foreach (var k in toRemove)
            MemoryCache.Remove(k);
    }

    private static WaveformPyramid? LoadFromDisk(string key)
    {
        var path = Path.Combine(CacheDirectory, key + ".wfc");
        if (!File.Exists(path)) return null;
        try
        {
            using var fs = File.OpenRead(path);
            using var br = new BinaryReader(fs);
            
            // Check version byte
            var version = br.ReadByte();
            if (version == 2)
            {
                // Version 2: stereo support
                var totalSamples = br.ReadInt64();
                var sampleRate = br.ReadInt32();
                var levelCount = br.ReadInt32();
                var isStereo = br.ReadBoolean();
                
                if (levelCount <= 0 || levelCount > 64) return null;
                
                var levels = new List<List<double>>(levelCount);
                var barCounts = new List<int>(levelCount);
                for (var i = 0; i < levelCount; i++)
                {
                    var bars = br.ReadInt32();
                    if (bars <= 0 || bars > 1000000) return null;
                    var list = new List<double>(bars);
                    for (var j = 0; j < bars; j++)
                        list.Add(br.ReadDouble());
                    levels.Add(list);
                    barCounts.Add(bars);
                }
                
                List<List<double>>? leftLevels = null;
                List<List<double>>? rightLevels = null;
                
                if (isStereo)
                {
                    leftLevels = new List<List<double>>(levelCount);
                    rightLevels = new List<List<double>>(levelCount);
                    for (var i = 0; i < levelCount; i++)
                    {
                        var bars = br.ReadInt32();
                        var leftList = new List<double>(bars);
                        for (var j = 0; j < bars; j++)
                            leftList.Add(br.ReadDouble());
                        leftLevels.Add(leftList);
                        
                        var rightList = new List<double>(bars);
                        for (var j = 0; j < bars; j++)
                            rightList.Add(br.ReadDouble());
                        rightLevels.Add(rightList);
                    }
                }
                
                return new WaveformPyramid(levels, totalSamples, sampleRate, barCounts, leftLevels, rightLevels);
            }
            else
            {
                // Version 1 (legacy): rewind and read old format
                fs.Seek(0, SeekOrigin.Begin);
                var totalSamples = br.ReadInt64();
                var sampleRate = br.ReadInt32();
                var levelCount = br.ReadInt32();
                if (levelCount <= 0 || levelCount > 64) return null;
                var levels = new List<List<double>>(levelCount);
                var barCounts = new List<int>(levelCount);
                for (var i = 0; i < levelCount; i++)
                {
                    var bars = br.ReadInt32();
                    if (bars <= 0 || bars > 1000000) return null;
                    var list = new List<double>(bars);
                    for (var j = 0; j < bars; j++)
                        list.Add(br.ReadDouble());
                    levels.Add(list);
                    barCounts.Add(bars);
                }
                return new WaveformPyramid(levels, totalSamples, sampleRate, barCounts);
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("WAVEFORM_CACHE", $"LoadFromDisk: {ex.Message}");
            try { File.Delete(path); } catch { }
            return null;
        }
    }

    private static void SaveToDisk(string key, string filePath, DateTime lastWrite, WaveformPyramid pyramid)
    {
        var path = Path.Combine(CacheDirectory, key + ".wfc");
        var metaPath = path + ".meta";
        using (var fs = File.Create(path))
        using (var bw = new BinaryWriter(fs))
        {
            bw.Write((byte)2); // Version 2 format
            bw.Write(pyramid.TotalSamples);
            bw.Write(pyramid.SampleRate);
            bw.Write(pyramid.Levels.Count);
            bw.Write(pyramid.IsStereo);
            
            foreach (var level in pyramid.Levels)
            {
                bw.Write(level.Count);
                foreach (var v in level)
                    bw.Write(v);
            }
            
            if (pyramid.IsStereo && pyramid.LeftLevels != null && pyramid.RightLevels != null)
            {
                for (var i = 0; i < pyramid.LeftLevels.Count; i++)
                {
                    var leftLevel = pyramid.LeftLevels[i];
                    var rightLevel = pyramid.RightLevels[i];
                    
                    bw.Write(leftLevel.Count);
                    foreach (var v in leftLevel)
                        bw.Write(v);
                    
                    foreach (var v in rightLevel)
                        bw.Write(v);
                }
            }
        }
        File.WriteAllText(metaPath, $"{filePath}|{lastWrite:O}", Encoding.UTF8);
    }

    private sealed class CacheEntry
    {
        public WaveformPyramid Pyramid { get; set; } = null!;
        public DateTime LastAccessUtc { get; set; }
        public string? FilePath { get; set; }
    }
}
