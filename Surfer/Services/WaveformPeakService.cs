using System;
using System.Collections.Generic;
using System.IO;
using ManagedBass;
using Surfer.Models;

namespace Surfer.Services;

/// <summary>
/// Computes waveform peak values from audio files (WAV, MP3, MP2) for display.
/// Supports single-resolution peaks and multi-resolution (pyramid) for sample-accurate zoom.
/// </summary>
public static class WaveformPeakService
{
    private const int MaxPeaks = 1000;

    /// <summary>Bar counts for pyramid levels (coarsest to finest). Resolution-independent, time-based.</summary>
    private static readonly int[] PyramidBarCounts = { 256, 512, 1024, 2048, 4096, 8192, 16384, 32768 };

    /// <summary>
    /// Compute peak values (0-1) from file with a fixed maximum bar count. Returns empty list on error.
    /// </summary>
    public static List<double> ComputePeaks(string filePath, int? maxBins = null)
    {
        var bins = maxBins ?? MaxPeaks;
        return ComputePeaksInternal(filePath, bins, out _) ?? new List<double>();
    }

    /// <summary>
    /// Compute a multi-resolution (pyramid) waveform for sample-accurate display across zoom/DPI.
    /// Returns null on error. Caller can cache the result (e.g. via WaveformCacheService).
    /// </summary>
    public static WaveformPyramid? ComputePyramid(string filePath)
    {
        if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            return null;

        if (!BassDeviceService.EnsureInitialized())
            return null;

        int handle = 0;
        try
        {
            handle = Bass.CreateStream(filePath, 0, 0, BassFlags.Decode);
            if (handle == 0) return null;

            var len = Bass.ChannelGetLength(handle, PositionFlags.Bytes);
            if (len <= 0) return null;

            if (!Bass.ChannelGetInfo(handle, out var info))
                return null;

            var channels = Math.Max(1, info.Channels);
            var bytesPerFrame = channels * 2;
            var totalSamples = (long)(len / bytesPerFrame);
            var sampleRate = info.Frequency;

            var levels = new List<List<double>>();
            var leftLevels = new List<List<double>>();
            var rightLevels = new List<List<double>>();
            var barCounts = new List<int>();
            var isStereo = channels >= 2;

            foreach (var maxBars in PyramidBarCounts)
            {
                if (maxBars > totalSamples / 4) break; // avoid too many bars for short files
                if (Bass.ChannelSetPosition(handle, 0, PositionFlags.Bytes) == false)
                    break;
                
                if (isStereo)
                {
                    var (mixed, left, right) = ComputeStereoPeaksWithHandle(handle, totalSamples, channels, maxBars);
                    if (mixed.Count == 0) break;
                    levels.Add(mixed);
                    leftLevels.Add(left);
                    rightLevels.Add(right);
                    barCounts.Add(mixed.Count);
                }
                else
                {
                    var peaks = ComputePeaksWithHandle(handle, totalSamples, channels, maxBars);
                    if (peaks.Count == 0) break;
                    levels.Add(peaks);
                    barCounts.Add(peaks.Count);
                }
            }

            if (levels.Count == 0) return null;

            Bass.StreamFree(handle);
            handle = 0;

            return new WaveformPyramid(
                levels,
                totalSamples,
                sampleRate,
                barCounts,
                isStereo ? leftLevels : null,
                isStereo ? rightLevels : null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"WaveformPeakService.ComputePyramid: {ex.Message}");
            return null;
        }
        finally
        {
            if (handle != 0)
                Bass.StreamFree(handle);
        }
    }

    /// <summary>
    /// Compute peaks for display; optionally returns total samples for pyramid/cache key.
    /// </summary>
    internal static List<double>? ComputePeaksInternal(string filePath, int maxBins, out long totalSamples)
    {
        totalSamples = 0;
        if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            return null;

        if (!BassDeviceService.EnsureInitialized())
            return null;

        int handle = 0;
        try
        {
            handle = Bass.CreateStream(filePath, 0, 0, BassFlags.Decode);
            if (handle == 0) return null;

            var len = Bass.ChannelGetLength(handle, PositionFlags.Bytes);
            if (len <= 0) return null;

            if (!Bass.ChannelGetInfo(handle, out var info))
                return null;

            var channels = Math.Max(1, info.Channels);
            var bytesPerFrame = channels * 2;
            totalSamples = len / bytesPerFrame;
            var bins = Math.Min(maxBins, Math.Max(1, (int)(totalSamples / 500)));
            var peaks = ComputePeaksWithHandle(handle, totalSamples, channels, bins);
            return peaks;
        }
        finally
        {
            if (handle != 0)
                Bass.StreamFree(handle);
        }
    }

    private static List<double> ComputePeaksWithHandle(int handle, long totalSamples, int channels, int bins)
    {
        var peaks = new List<double>(bins);
        var samplesPerBin = Math.Max(1, (int)(totalSamples / bins));
        var buffer = new short[samplesPerBin * channels];
        var bufBytes = buffer.Length * sizeof(short);

        for (var b = 0; b < bins; b++)
        {
            var read = Bass.ChannelGetData(handle, buffer, bufBytes);
            if (read <= 0) break;

            var count = read / (channels * sizeof(short));
            var peak = 0.0;
            for (var i = 0; i < count * channels; i++)
            {
                var v = Math.Abs(buffer[i] / 32768.0);
                if (v > peak) peak = v;
            }
            peaks.Add(Math.Min(1.0, peak));
        }

        return peaks;
    }

    private static (List<double> mixed, List<double> left, List<double> right) ComputeStereoPeaksWithHandle(
        int handle, long totalSamples, int channels, int bins)
    {
        var mixedPeaks = new List<double>(bins);
        var leftPeaks = new List<double>(bins);
        var rightPeaks = new List<double>(bins);
        var samplesPerBin = Math.Max(1, (int)(totalSamples / bins));
        var buffer = new short[samplesPerBin * channels];
        var bufBytes = buffer.Length * sizeof(short);

        for (var b = 0; b < bins; b++)
        {
            var read = Bass.ChannelGetData(handle, buffer, bufBytes);
            if (read <= 0) break;

            var count = read / (channels * sizeof(short));
            var peakLeft = 0.0;
            var peakRight = 0.0;

            for (var i = 0; i < count; i++)
            {
                var left = Math.Abs(buffer[i * channels] / 32768.0);
                var right = channels > 1 ? Math.Abs(buffer[i * channels + 1] / 32768.0) : left;
                if (left > peakLeft) peakLeft = left;
                if (right > peakRight) peakRight = right;
            }

            leftPeaks.Add(Math.Min(1.0, peakLeft));
            rightPeaks.Add(Math.Min(1.0, peakRight));
            mixedPeaks.Add(Math.Min(1.0, Math.Max(peakLeft, peakRight)));
        }

        return (mixedPeaks, leftPeaks, rightPeaks);
    }
}
