using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using ManagedBass;

namespace Surfer.Services;

/// <summary>
/// ManagedBass-based microphone recording. Records to WAV (PCM 16-bit stereo 44.1kHz).
/// Core: startRecording, stopRecording, ActiveSoundRecorder1.
/// </summary>
public static class AudioRecordingService
{
    private static int _recordHandle;
    private static RecordProcedure? _recordProc;
    private static readonly object _recordLock = new();
    private static readonly List<byte[]> _recordedChunks = new();
    private static string? _currentRecordPath;
    private static bool _recordingInitialized;

    private const int SampleRate = 44100;
    private const int Channels = 2; // stereo
    private const int BitsPerSample = 16;

    /// <summary>Gets the voicerecorder folder path. Core: defLocalDocumentsPath + voicerecorder\{Year}\{Month}\{Day}\</summary>
    public static string GetVoicerecorderFolder()
    {
        var basePath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        if (string.IsNullOrEmpty(basePath))
            basePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Documents");
        if (string.IsNullOrEmpty(basePath))
            basePath = ConfigService.LocalSettingsPath;
        var now = DateTime.Now;
        var folder = Path.Combine(basePath, "Surfer", "voicerecorder",
            now.Year.ToString(), now.Month.ToString("D2"), now.Day.ToString("D2"));
        ConfigService.EnsureDirectory(folder);
        return folder;
    }

    /// <summary>Ensure BASS and recording device are initialized.</summary>
    private static bool EnsureRecordingReady()
    {
        if (_recordingInitialized)
            return true;

        try
        {
            // On Windows, RecordInit can work without Init. Try RecordInit first.
            // If that fails, init BASS with default device (0) then retry.
            if (!Bass.RecordInit(-1))
            {
                var err = Bass.LastError;
                // Try BASS Init with default device first (required on some platforms)
                if (!Bass.Init() && Bass.LastError != Errors.Already)
                {
                    SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioRecordingService: BASS Init failed: {Bass.LastError}");
                    return false;
                }
                if (!Bass.RecordInit(-1))
                {
                    SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioRecordingService: RecordInit failed: {Bass.LastError}");
                    return false;
                }
            }

            _recordingInitialized = true;
            return true;
        }
        catch (DllNotFoundException ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioRecordingService: BASS native DLL not found. {ex.Message}. Download from https://www.un4seen.com/bass.html and place bass.dll in the application folder.");
            return false;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioRecordingService EnsureRecordingReady: {ex.Message}");
            return false;
        }
    }

    /// <summary>Start recording from default microphone. Returns output file path or error.</summary>
    public static (bool Ok, string FilePathOrError) StartRecording()
    {
        lock (_recordLock)
        {
            if (_recordHandle != 0)
                return (false, "Recording already in progress.");

            if (!EnsureRecordingReady())
                return (false, "Could not initialize audio recording. Check microphone access.");

            _recordedChunks.Clear();
            var folder = GetVoicerecorderFolder();
            var now = DateTime.Now;
            var fileName = $"record_{now:yyMMdd-HHmmss}.wav";
            _currentRecordPath = Path.Combine(folder, fileName);

            _recordProc ??= RecordProc;
            _recordHandle = Bass.RecordStart(SampleRate, Channels, BassFlags.RecordPause, _recordProc, IntPtr.Zero);

            if (_recordHandle == 0)
            {
                var err = Bass.LastError;
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioRecordingService RecordStart failed: {err}");
                return (false, $"Recording failed: {err}");
            }

            if (!Bass.ChannelPlay(_recordHandle, false))
            {
                var err = Bass.LastError;
                Bass.StreamFree(_recordHandle);
                _recordHandle = 0;
                return (false, $"Recording start failed: {err}");
            }

            SoundBrowserErrorLog.ErrorLogWrite("", $"AudioRecordingService: Recording started -> {_currentRecordPath}");
            return (true, _currentRecordPath);
        }
    }

    private static bool RecordProc(int handle, IntPtr buffer, int length, IntPtr user)
    {
        if (length <= 0 || buffer == IntPtr.Zero)
            return true;

        try
        {
            var chunk = new byte[length];
            Marshal.Copy(buffer, chunk, 0, length);
            lock (_recordLock)
            {
                _recordedChunks.Add(chunk);
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioRecordingService RecordProc: {ex.Message}");
        }

        return true; // continue recording
    }

    /// <summary>Stop recording and save to WAV file. Returns saved path or error.</summary>
    public static (bool Ok, string FilePathOrError) StopRecording()
    {
        lock (_recordLock)
        {
            if (_recordHandle == 0)
                return (false, "No recording in progress.");

            try
            {
                Bass.ChannelStop(_recordHandle);
                Bass.StreamFree(_recordHandle);
                _recordHandle = 0;
            }
            catch (Exception ex)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioRecordingService StopRecording stop: {ex.Message}");
            }

            var path = _currentRecordPath ?? Path.Combine(GetVoicerecorderFolder(), $"record_{DateTime.Now:yyMMdd-HHmmss}.wav");
            _currentRecordPath = null;

            try
            {
                var totalBytes = 0;
                foreach (var chunk in _recordedChunks)
                    totalBytes += chunk.Length;

                if (totalBytes == 0)
                {
                    _recordedChunks.Clear();
                    return (false, "No audio data recorded.");
                }

                using var fs = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None);
                WriteWavHeader(fs, totalBytes);
                foreach (var chunk in _recordedChunks)
                    fs.Write(chunk, 0, chunk.Length);
                _recordedChunks.Clear();

                SoundBrowserErrorLog.ErrorLogWrite("", $"AudioRecordingService: Saved {path} ({totalBytes} bytes)");
                return (true, path);
            }
            catch (Exception ex)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioRecordingService StopRecording save: {ex.Message}");
                _recordedChunks.Clear();
                return (false, ex.Message);
            }
        }
    }

    /// <summary>Pause recording.</summary>
    public static bool PauseRecording()
    {
        lock (_recordLock)
        {
            if (_recordHandle == 0) return false;
            return Bass.ChannelPause(_recordHandle);
        }
    }

    /// <summary>Resume recording.</summary>
    public static bool ResumeRecording()
    {
        lock (_recordLock)
        {
            if (_recordHandle == 0) return false;
            return Bass.ChannelPlay(_recordHandle, false);
        }
    }

    /// <summary>Check if recording is active.</summary>
    public static bool IsRecording => _recordHandle != 0 && Bass.ChannelIsActive(_recordHandle) == PlaybackState.Playing;

    /// <summary>Check if recording is paused.</summary>
    public static bool IsPaused => _recordHandle != 0 && Bass.ChannelIsActive(_recordHandle) == PlaybackState.Paused;

    /// <summary>Get current recording level (0-1 per channel). Returns (0,0) if not recording.</summary>
    public static (float Left, float Right) GetCurrentLevel()
    {
        lock (_recordLock)
        {
            if (_recordHandle == 0)
                return (0, 0);
            try
            {
                var level = Bass.ChannelGetLevel(_recordHandle);
                if (level < 0)
                    return (0, 0);
                var left = (level & 0xFFFF) / 32768f;
                var right = (level >> 16) / 32768f;
                return (Math.Min(1f, left), Math.Min(1f, right));
            }
            catch
            {
                return (0, 0);
            }
        }
    }

    /// <summary>Get recording position in bytes (for duration display).</summary>
    public static long GetRecordingPosition()
    {
        lock (_recordLock)
        {
            if (_recordHandle == 0)
                return 0;
            try
            {
                return Bass.ChannelGetPosition(_recordHandle);
            }
            catch
            {
                return 0;
            }
        }
    }

    private static void WriteWavHeader(Stream stream, int dataBytes)
    {
        var byteRate = SampleRate * Channels * (BitsPerSample / 8);
        var blockAlign = (short)(Channels * (BitsPerSample / 8));
        var dataSize = dataBytes;
        var fileSize = 36 + dataSize;

        using var bw = new BinaryWriter(stream);
        bw.Write(new[] { 'R', 'I', 'F', 'F' });
        bw.Write(fileSize);
        bw.Write(new[] { 'W', 'A', 'V', 'E' });
        bw.Write(new[] { 'f', 'm', 't', ' ' });
        bw.Write(16); // fmt chunk size
        bw.Write((short)1); // PCM
        bw.Write((short)Channels);
        bw.Write(SampleRate);
        bw.Write(byteRate);
        bw.Write(blockAlign);
        bw.Write((short)BitsPerSample);
        bw.Write(new[] { 'd', 'a', 't', 'a' });
        bw.Write(dataSize);
    }
}
