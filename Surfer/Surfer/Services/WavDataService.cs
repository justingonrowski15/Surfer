using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Surfer.ViewModels;

namespace Surfer.Services;

/// <summary>
/// Enumerates WAV folders and files from a configured root path (file-system only, no database).
/// </summary>
public static class WavDataService
{
    private static string _wavRootPath = string.Empty;

    /// <summary>Root path for Wav folders (e.g. from INI Browser/Path or app settings). Empty = not configured.</summary>
    public static string WavRootPath
    {
        get => _wavRootPath;
        set => _wavRootPath = value ?? string.Empty;
    }

    /// <summary>
    /// Load folders for the left panel: "All wavs" plus subfolders of the root path.
    /// Returns (folders, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static Task<(IReadOnlyList<WavFolderItem> Folders, string? ErrorMessage)> LoadFoldersAsync(
        CancellationToken cancellationToken = default)
    {
        var list = new List<WavFolderItem>();
        try
        {
            if (string.IsNullOrWhiteSpace(WavRootPath))
                return Task.FromResult<(IReadOnlyList<WavFolderItem>, string?)>((list, "Wav path not configured."));

            var root = WavRootPath.Trim();
            if (!Directory.Exists(root))
                return Task.FromResult<(IReadOnlyList<WavFolderItem>, string?)>((list, "Wav path does not exist."));

            list.Add(new WavFolderItem("All wavs", root));

            foreach (var dir in Directory.EnumerateDirectories(root).OrderBy(d => d, StringComparer.OrdinalIgnoreCase))
            {
                cancellationToken.ThrowIfCancellationRequested();
                var name = Path.GetFileName(dir);
                if (string.IsNullOrEmpty(name)) continue;
                list.Add(new WavFolderItem(name, dir));
            }

            return Task.FromResult<(IReadOnlyList<WavFolderItem>, string?)>((list, null));
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"WavDataService LoadFolders: {ex.Message}");
            return Task.FromResult<(IReadOnlyList<WavFolderItem>, string?)>((list, ex.Message));
        }
    }

    /// <summary>
    /// Load .wav files in the given folder path. "All wavs" means root path; otherwise folderPath is a subfolder.
    /// Returns (items, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static Task<(IReadOnlyList<WavItem> Items, string? ErrorMessage)> LoadWavFilesAsync(
        string? folderPath,
        CancellationToken cancellationToken = default)
    {
        var list = new List<WavItem>();
        try
        {
            var root = string.IsNullOrWhiteSpace(WavRootPath) ? null : WavRootPath.Trim();
            if (root == null || !Directory.Exists(root))
                return Task.FromResult<(IReadOnlyList<WavItem>, string?)>((list, "Wav path not configured or does not exist."));

            var searchDir = string.IsNullOrWhiteSpace(folderPath) ? root : folderPath.Trim();
            if (!Directory.Exists(searchDir))
                return Task.FromResult<(IReadOnlyList<WavItem>, string?)>((list, "Folder does not exist."));

            foreach (var file in Directory.EnumerateFiles(searchDir, "*.wav", SearchOption.TopDirectoryOnly))
            {
                cancellationToken.ThrowIfCancellationRequested();
                var name = Path.GetFileName(file);
                if (string.IsNullOrEmpty(name)) continue;
                var info = new FileInfo(file);
                var (lengthMs, sampleRate, bitsPerSample) = GetWavInfo(file);
                var lengthStr = lengthMs.HasValue && lengthMs.Value > 0 ? FormatMs(lengthMs.Value) : "--:--";
                var lastModified = info.LastWriteTimeUtc.ToString("yyyy.MM.dd HH:mm:ss");
                var audioFormat = FormatAudioFormat(sampleRate, bitsPerSample);
                list.Add(new WavItem(name, file, lengthStr, lengthMs ?? 0, lastModified, audioFormat));
            }

            return Task.FromResult<(IReadOnlyList<WavItem>, string?)>((list, null));
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"WavDataService LoadWavFiles: {ex.Message}");
            return Task.FromResult<(IReadOnlyList<WavItem>, string?)>((list, ex.Message));
        }
    }

    /// <summary>Returns (lengthMs, sampleRate, bitsPerSample). sampleRate/bitsPerSample may be 0 if unknown.</summary>
    private static (long? lengthMs, int sampleRate, int bitsPerSample) GetWavInfo(string filePath)
    {
        try
        {
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read);
            if (fs.Length < 44) return (null, 0, 0);
            var header = new byte[44];
            if (fs.Read(header, 0, 44) < 44) return (null, 0, 0);
            if (header[0] != 'R' || header[1] != 'I' || header[2] != 'F' || header[3] != 'F') return (null, 0, 0);
            if (header[8] != 'W' || header[9] != 'A' || header[10] != 'V' || header[11] != 'E') return (null, 0, 0);
            var sampleRate = BitConverter.ToInt32(header, 24);
            var byteRate = BitConverter.ToInt32(header, 28);
            var bitsPerSample = header.Length >= 36 ? BitConverter.ToInt16(header, 34) : (short)0;
            if (sampleRate < 0) sampleRate = 0;
            if (bitsPerSample < 0) bitsPerSample = 0;
            long? lengthMs = null;
            if (byteRate > 0)
            {
                var dataLen = (int)Math.Min(fs.Length - 44, int.MaxValue);
                lengthMs = (long)(dataLen * 1000.0 / byteRate);
            }
            return (lengthMs, sampleRate, bitsPerSample);
        }
        catch
        {
            return (null, 0, 0);
        }
    }

    private static string FormatAudioFormat(int sampleRate, int bitsPerSample)
    {
        if (sampleRate <= 0 && bitsPerSample <= 0) return "0Hz 16 bit 0";
        if (sampleRate <= 0) return $"{bitsPerSample} bit";
        if (bitsPerSample <= 0) return $"{sampleRate}Hz";
        return $"{sampleRate}Hz {bitsPerSample} bit";
    }

    private static string FormatMs(long ms)
    {
        var sec = ms / 1000;
        var min = sec / 60;
        sec %= 60;
        return $"{min}:{sec:D2}";
    }
}
