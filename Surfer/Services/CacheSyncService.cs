using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Avalonia.Threading;
using Surfer.ViewModels;

namespace Surfer.Services;

/// <summary>
/// Background service that compares cache data with database and updates cache when changes are detected.
/// Runs on a separate thread to avoid blocking the UI.
/// </summary>
public class CacheSyncService : IDisposable
{
    private CancellationTokenSource? _cancellationTokenSource;
    private Task? _syncTask;
    private readonly object _lockObject = new();
    private bool _isRunning;

    /// <summary>
    /// Action to update status message (called from UI thread)
    /// </summary>
    public Action<string>? StatusUpdateCallback { get; set; }

    /// <summary>
    /// Start background sync process
    /// </summary>
    public void StartSync()
    {
        lock (_lockObject)
        {
            if (_isRunning) return;
            _isRunning = true;
            _cancellationTokenSource = new CancellationTokenSource();
            _syncTask = Task.Run(() => SyncLoop(_cancellationTokenSource.Token));
        }
    }

    /// <summary>
    /// Stop background sync process
    /// </summary>
    public void StopSync()
    {
        lock (_lockObject)
        {
            if (!_isRunning) return;
            _cancellationTokenSource?.Cancel();
            try
            {
                _syncTask?.Wait(TimeSpan.FromSeconds(5));
            }
            catch { }
            _isRunning = false;
        }
    }

    private async Task SyncLoop(CancellationToken cancellationToken)
    {
        // Wait a bit before starting sync to let app initialize
        await Task.Delay(TimeSpan.FromSeconds(5), cancellationToken);

        while (!cancellationToken.IsCancellationRequested)
        {
            try
            {
                await SyncCacheWithDatabaseAsync(cancellationToken);
                
                // Sync every 30 seconds
                await Task.Delay(TimeSpan.FromSeconds(30), cancellationToken);
            }
            catch (OperationCanceledException)
            {
                break;
            }
            catch (Exception ex)
            {
                SoundBrowserErrorLog.ErrorLogWrite("CACHE", $"Sync error: {ex.Message}");
                await Task.Delay(TimeSpan.FromSeconds(10), cancellationToken);
            }
        }
    }

    private async Task SyncCacheWithDatabaseAsync(CancellationToken cancellationToken)
    {
        UpdateStatus("Syncing cache with database...");

        var cache = await CacheService.LoadCacheAsync(cancellationToken);
        if (cache == null)
        {
            UpdateStatus("No cache found, will create on next save.");
            return;
        }

        var hasChanges = false;

        // Compare categories
        try
        {
            var (dbCategories, error) = await SoundBrowserDataGet.GetSongCategoryAsync(cancellationToken);
            if (error == null && dbCategories != null)
            {
                var cacheCategoryNames = cache.Categories.Select(c => c.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
                var dbCategoryNames = dbCategories.Select(c => c.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
                
                if (!cacheCategoryNames.SetEquals(dbCategoryNames))
                {
                    hasChanges = true;
                    cache.Categories = dbCategories.ToList();
                    UpdateStatus("Categories updated in cache.");
                }
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CACHE", $"Error syncing categories: {ex.Message}");
        }

        // Compare songs (sample check - compare first 100 songs' last modified dates)
        try
        {
            var (dbSongs, error) = await SoundBrowserDataGet.LoadSongsAsync(limit: 100, cancellationToken: cancellationToken);
            if (error == null && dbSongs != null && dbSongs.Count > 0)
            {
                var cacheSongDict = cache.Songs.Take(100).ToDictionary(s => s.Id, s => s.LastModified);
                var dbSongDict = dbSongs.ToDictionary(s => s.Id, s => s.LastModified);
                
                foreach (var dbSong in dbSongs)
                {
                    if (!cacheSongDict.TryGetValue(dbSong.Id, out var cacheModDate) ||
                        cacheModDate != dbSong.LastModified)
                    {
                        hasChanges = true;
                        // Update or add song in cache
                        var existing = cache.Songs.FirstOrDefault(s => s.Id == dbSong.Id);
                        if (existing != null)
                            cache.Songs.Remove(existing);
                        cache.Songs.Add(dbSong);
                    }
                }
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CACHE", $"Error syncing songs: {ex.Message}");
        }

        // Compare jingles
        try
        {
            var (dbJingleCategories, error) = await SoundBrowserDataGet.GetJingleCategoriesAsync(cancellationToken);
            if (error == null && dbJingleCategories != null)
            {
                var cacheJingleCategoryIds = cache.JingleCategories.Select(c => c.Id).ToHashSet();
                var dbJingleCategoryIds = dbJingleCategories.Select(c => c.Id).ToHashSet();
                
                if (!cacheJingleCategoryIds.SetEquals(dbJingleCategoryIds))
                {
                    hasChanges = true;
                    cache.JingleCategories = dbJingleCategories.ToList();
                    UpdateStatus("Jingle categories updated in cache.");
                }
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CACHE", $"Error syncing jingles: {ex.Message}");
        }

        // Compare CLX
        try
        {
            var (dbClxCategories, error) = await SoundBrowserDataGet.GetCLXCategoriesAsync(cancellationToken);
            if (error == null && dbClxCategories != null)
            {
                var cacheClxCategoryIds = cache.CLXCategories.Select(c => c.Id).ToHashSet();
                var dbClxCategoryIds = dbClxCategories.Select(c => c.Id).ToHashSet();
                
                if (!cacheClxCategoryIds.SetEquals(dbClxCategoryIds))
                {
                    hasChanges = true;
                    cache.CLXCategories = dbClxCategories.ToList();
                    UpdateStatus("CLX categories updated in cache.");
                }
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CACHE", $"Error syncing CLX: {ex.Message}");
        }

        // Compare Voice
        try
        {
            var (dbVoiceCategories, error) = await SoundBrowserDataGet.GetVoiceCategoriesAsync(cancellationToken);
            if (error == null && dbVoiceCategories != null)
            {
                var cacheVoiceCategoryIds = cache.VoiceCategories.Select(c => c.Id).ToHashSet();
                var dbVoiceCategoryIds = dbVoiceCategories.Select(c => c.Id).ToHashSet();
                
                if (!cacheVoiceCategoryIds.SetEquals(dbVoiceCategoryIds))
                {
                    hasChanges = true;
                    cache.VoiceCategories = dbVoiceCategories.ToList();
                    UpdateStatus("Voice categories updated in cache.");
                }
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CACHE", $"Error syncing Voice: {ex.Message}");
        }

        if (hasChanges)
        {
            await CacheService.SaveCacheAsync(cache, cancellationToken);
            UpdateStatus("Cache synchronized with database.");
        }
        else
        {
            UpdateStatus("Cache is up to date.");
        }
    }

    private void UpdateStatus(string message)
    {
        if (StatusUpdateCallback != null)
        {
            Dispatcher.UIThread.Post(() => StatusUpdateCallback(message));
        }
    }

    public void Dispose()
    {
        StopSync();
        _cancellationTokenSource?.Dispose();
    }
}
