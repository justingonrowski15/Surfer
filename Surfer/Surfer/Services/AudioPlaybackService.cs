using System;
using ManagedBass;

namespace Surfer.Services;

/// <summary>
/// ManagedBass-based playback for Rec panel. Plays WAV/MP3/MP2 files.
/// </summary>
public static class AudioPlaybackService
{
    private static int _playHandle;
    private static SyncProcedure? _endSync;
    private static Action? _onPlaybackEnded;

    /// <summary>Subscribe to be notified when playback ends (e.g. reached end of file).</summary>
    public static event Action? PlaybackEnded
    {
        add => _onPlaybackEnded += value;
        remove => _onPlaybackEnded -= value;
    }

    private static bool EnsureBass()
    {
        try
        {
            if (!Bass.Init(-1, 44100, DeviceInitFlags.Default, IntPtr.Zero) && Bass.LastError != Errors.Already)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioPlaybackService: BASS Init failed: {Bass.LastError}");
                return false;
            }
            return true;
        }
        catch (DllNotFoundException ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioPlaybackService: BASS native DLL not found. {ex.Message}. Download from https://www.un4seen.com/bass.html and place bass.dll in the application folder.");
            return false;
        }
    }

    private static void EndSyncProc(int handle, int channel, int data, IntPtr user)
    {
        _playHandle = 0;
        try { _onPlaybackEnded?.Invoke(); } catch { /* UI thread marshal */ }
    }

    /// <summary>Start playing file from start or current position. Returns (ok, message).</summary>
    public static (bool Ok, string Message) Play(string filePath, bool fromStart = true)
    {
        if (string.IsNullOrEmpty(filePath) || !System.IO.File.Exists(filePath))
            return (false, "File not found.");

        if (!EnsureBass())
            return (false, "Could not initialize audio.");

        Stop();

        try
        {
            _playHandle = Bass.CreateStream(filePath, 0, 0, BassFlags.Default);
            if (_playHandle == 0)
            {
                var err = Bass.LastError;
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioPlaybackService CreateStream: {err}");
                return (false, $"Play failed: {err}");
            }

            if (fromStart && !Bass.ChannelSetPosition(_playHandle, 0, PositionFlags.Bytes))
                SoundBrowserErrorLog.ErrorLogWrite("", "AudioPlaybackService: SetPosition start failed");

            _endSync ??= EndSyncProc;
            Bass.ChannelSetSync(_playHandle, SyncFlags.End, 0, _endSync, IntPtr.Zero);

            if (!Bass.ChannelPlay(_playHandle, false))
            {
                var err = Bass.LastError;
                Bass.StreamFree(_playHandle);
                _playHandle = 0;
                return (false, $"Play failed: {err}");
            }

            SoundBrowserErrorLog.ErrorLogWrite("", $"AudioPlaybackService: Playing {System.IO.Path.GetFileName(filePath)}");
            return (true, "Playing.");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioPlaybackService Play: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Stop playback.</summary>
    public static void Stop()
    {
        if (_playHandle == 0) return;
        try
        {
            Bass.ChannelStop(_playHandle);
            Bass.StreamFree(_playHandle);
        }
        catch (Exception ex) { SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioPlaybackService Stop: {ex.Message}"); }
        _playHandle = 0;
    }

    /// <summary>Pause playback.</summary>
    public static bool Pause()
    {
        if (_playHandle == 0) return false;
        return Bass.ChannelPause(_playHandle);
    }

    /// <summary>Resume playback.</summary>
    public static bool Resume()
    {
        if (_playHandle == 0) return false;
        return Bass.ChannelPlay(_playHandle, false);
    }

    /// <summary>Get current position in seconds. Returns 0 if not playing.</summary>
    public static double GetPositionSeconds()
    {
        if (_playHandle == 0) return 0;
        try
        {
            var pos = Bass.ChannelGetPosition(_playHandle);
            return pos >= 0 ? Bass.ChannelBytes2Seconds(_playHandle, pos) : 0;
        }
        catch { return 0; }
    }

    /// <summary>Get total length in seconds. Returns 0 if no stream.</summary>
    public static double GetLengthSeconds()
    {
        if (_playHandle == 0) return 0;
        try
        {
            var len = Bass.ChannelGetLength(_playHandle, PositionFlags.Bytes);
            return len >= 0 ? Bass.ChannelBytes2Seconds(_playHandle, len) : 0;
        }
        catch { return 0; }
    }

    /// <summary>Get length of file in seconds without loading. Returns 0 if failed.</summary>
    public static double GetFileLengthSeconds(string filePath)
    {
        if (string.IsNullOrEmpty(filePath) || !System.IO.File.Exists(filePath)) return 0;
        if (!EnsureBass()) return 0;
        try
        {
            var h = Bass.CreateStream(filePath, 0, 0, BassFlags.Decode);
            if (h == 0) return 0;
            var len = Bass.ChannelGetLength(h, PositionFlags.Bytes);
            var sec = len >= 0 ? Bass.ChannelBytes2Seconds(h, len) : 0;
            Bass.StreamFree(h);
            return sec;
        }
        catch { return 0; }
    }

    /// <summary>Seek to position in seconds.</summary>
    public static bool Seek(double seconds)
    {
        if (_playHandle == 0) return false;
        try
        {
            var pos = Bass.ChannelSeconds2Bytes(_playHandle, seconds);
            return Bass.ChannelSetPosition(_playHandle, pos, PositionFlags.Bytes);
        }
        catch { return false; }
    }

    /// <summary>Seek backward by seconds.</summary>
    public static bool SeekBackward(double seconds = 5)
    {
        var pos = GetPositionSeconds();
        var target = Math.Max(0, pos - seconds);
        return Seek(target);
    }

    /// <summary>Seek forward by seconds.</summary>
    public static bool SeekForward(double seconds = 5)
    {
        var pos = GetPositionSeconds();
        var len = GetLengthSeconds();
        var target = Math.Min(len, pos + seconds);
        return Seek(target);
    }

    /// <summary>Set volume 0-1. Applies to current stream.</summary>
    public static bool SetVolume(float volume)
    {
        if (_playHandle == 0) return false;
        return Bass.ChannelSetAttribute(_playHandle, ChannelAttribute.Volume, Math.Clamp(volume, 0, 1));
    }

    /// <summary>Check if playback is active (playing).</summary>
    public static bool IsPlaying => _playHandle != 0 && Bass.ChannelIsActive(_playHandle) == PlaybackState.Playing;

    /// <summary>Check if playback is paused.</summary>
    public static bool IsPaused => _playHandle != 0 && Bass.ChannelIsActive(_playHandle) == PlaybackState.Paused;

    /// <summary>Format seconds as MM:SS.mmm</summary>
    public static string FormatTime(double seconds)
    {
        var totalMs = (long)(seconds * 1000);
        var min = totalMs / 60000;
        var sec = (totalMs % 60000) / 1000;
        var frac = totalMs % 1000;
        return $"{min:D2}:{sec:D2}.{frac:D3}";
    }
}
