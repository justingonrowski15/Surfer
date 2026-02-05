using System;
using ManagedBass;

namespace Surfer.Services;

/// <summary>
/// Centralized BASS init and lifecycle. All audio services (Playback, Recording, WaveformPeak, AudioEdit)
/// must use EnsureInitialized() instead of calling Bass.Init() directly.
/// Thread affinity: BASS is not thread-safe; use from the main/UI thread or a single dedicated audio thread.
/// Cleanup order on app exit: 1) AudioPlaybackService.Stop 2) AudioRecordingService.StopRecording 3) BassDeviceService.Shutdown().
/// </summary>
public static class BassDeviceService
{
    private static readonly object Lock = new object();
    private static bool _initialized;
    private static bool _recordingInitialized;

    /// <summary>Default sample rate used for init (44.1 kHz).</summary>
    public const int DefaultSampleRate = 44100;

    /// <summary>Fired when the audio device was lost and reinitialization was attempted. Services may need to recreate streams.</summary>
    public static event Action? DeviceLost;

    /// <summary>Ensure BASS playback device is initialized. Call from any service that needs decode/playback. Returns true if ready.</summary>
    public static bool EnsureInitialized()
    {
        lock (Lock)
        {
            try
            {
                if (!Bass.Init(-1, DefaultSampleRate, DeviceInitFlags.Default, IntPtr.Zero) && Bass.LastError != Errors.Already)
                {
                    SoundBrowserErrorLog.ErrorLogWrite("ERR", $"BassDeviceService: BASS Init failed: {Bass.LastError}");
                    return false;
                }
                _initialized = true;
                return true;
            }
            catch (DllNotFoundException ex)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"BassDeviceService: BASS native DLL not found. {ex.Message}");
                return false;
            }
        }
    }

    /// <summary>Ensure BASS and recording device are initialized. Call from recording service. Returns true if ready.</summary>
    public static bool EnsureRecordingInitialized()
    {
        lock (Lock)
        {
            if (_recordingInitialized)
                return _initialized && true;

            try
            {
                if (!Bass.RecordInit(-1))
                {
                    if (!Bass.Init(-1, DefaultSampleRate, DeviceInitFlags.Default, IntPtr.Zero) && Bass.LastError != Errors.Already)
                    {
                        SoundBrowserErrorLog.ErrorLogWrite("ERR", $"BassDeviceService: BASS Init failed: {Bass.LastError}");
                        return false;
                    }
                    _initialized = true;
                    if (!Bass.RecordInit(-1))
                    {
                        SoundBrowserErrorLog.ErrorLogWrite("ERR", $"BassDeviceService: RecordInit failed: {Bass.LastError}");
                        return false;
                    }
                }
                else if (!_initialized)
                {
                    if (!Bass.Init(-1, DefaultSampleRate, DeviceInitFlags.Default, IntPtr.Zero) && Bass.LastError != Errors.Already)
                        return false;
                    _initialized = true;
                }
                _recordingInitialized = true;
                return true;
            }
            catch (DllNotFoundException ex)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"BassDeviceService: BASS native DLL not found. {ex.Message}");
                return false;
            }
        }
    }

    /// <summary>Try to reinitialize after device loss. Call when you get Device/Init/BufferLost errors. Returns true if reinit succeeded.</summary>
    public static bool TryReinitialize()
    {
        lock (Lock)
        {
            try
            {
                Bass.Free();
                _initialized = false;
                _recordingInitialized = false;
                if (!Bass.Init(-1, DefaultSampleRate, DeviceInitFlags.Default, IntPtr.Zero))
                {
                    SoundBrowserErrorLog.ErrorLogWrite("ERR", $"BassDeviceService TryReinitialize: {Bass.LastError}");
                    return false;
                }
                _initialized = true;
                if (!Bass.RecordInit(-1))
                    SoundBrowserErrorLog.ErrorLogWrite("", $"BassDeviceService: RecordInit after reinit failed: {Bass.LastError}");
                else
                    _recordingInitialized = true;
                try { DeviceLost?.Invoke(); } catch { /* ignore */ }
                return true;
            }
            catch (Exception ex)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"BassDeviceService TryReinitialize: {ex.Message}");
                return false;
            }
        }
    }

    /// <summary>Check if last BASS error is device-related (device lost, init failed, buffer lost).</summary>
    public static bool IsDeviceError(Errors error)
    {
        return error == Errors.Init || error == Errors.Device || error == Errors.BufferLost ||
               error == Errors.NotAvailable;
    }

    /// <summary>Shutdown BASS. Call only on app exit, after playback and recording have been stopped. Cleanup order: Playback.Stop → Recording.StopRecording → Shutdown().</summary>
    public static void Shutdown()
    {
        lock (Lock)
        {
            try
            {
                Bass.Free();
            }
            catch (Exception ex)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"BassDeviceService Shutdown: {ex.Message}");
            }
            _initialized = false;
            _recordingInitialized = false;
        }
    }

    /// <summary>Whether BASS has been successfully initialized (playback).</summary>
    public static bool IsInitialized => _initialized;

    /// <summary>Number of output devices (for future device selection / WASAPI).</summary>
    public static int DeviceCount
    {
        get
        {
            if (!EnsureInitialized()) return 0;
            try { return Bass.DeviceCount; } catch { return 0; }
        }
    }

    /// <summary>Get device info. Device 0 = default. For future ASIO/WASAPI device list.</summary>
    public static bool GetDeviceInfo(int device, out DeviceInfo info)
    {
        info = default;
        if (!EnsureInitialized()) return false;
        try { return Bass.GetDeviceInfo(device, out info); } catch { return false; }
    }
}
