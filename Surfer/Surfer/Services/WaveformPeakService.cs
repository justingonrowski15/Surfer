using System;
using System.Collections.Generic;
using System.IO;
using ManagedBass;

namespace Surfer.Services;

/// <summary>
/// Computes waveform peak values from audio files (WAV, MP3, MP2) for display.
/// Uses ManagedBass decode stream to read PCM and downsample to peak bars.
/// </summary>
public static class WaveformPeakService
{
    private const int MaxPeaks = 1000;

    /// <summary>
    /// Compute peak values (0-1) from file. Returns empty list on error.
    /// </summary>
    public static List<double> ComputePeaks(string filePath)
    {
        var peaks = new List<double>();
        if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            return peaks;

        try
        {
            if (!Bass.Init(-1, 44100, DeviceInitFlags.Default, IntPtr.Zero) && Bass.LastError != Errors.Already)
                return peaks;
        }
        catch (DllNotFoundException)
        {
            return peaks;
        }

        int handle = 0;
        try
        {
            handle = Bass.CreateStream(filePath, 0, 0, BassFlags.Decode);
            if (handle == 0)
                return peaks;

            var len = Bass.ChannelGetLength(handle, PositionFlags.Bytes);
            if (len <= 0) return peaks;

            if (!Bass.ChannelGetInfo(handle, out var info))
                return peaks;

            var channels = Math.Max(1, info.Channels);
            var bytesPerFrame = channels * 2; // 16-bit
            var totalSamples = (int)(len / bytesPerFrame);
            var bins = Math.Min(MaxPeaks, Math.Max(1, totalSamples / 500));
            var samplesPerBin = Math.Max(1, totalSamples / bins);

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
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"WaveformPeakService: {ex.Message}");
        }
        finally
        {
            if (handle != 0)
                Bass.StreamFree(handle);
        }

        return peaks;
    }
}
