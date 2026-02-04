
using System;
using System.Runtime.InteropServices;
using Un4seen.Bass;
using Un4seen.Bass.AddOn.Asio;

namespace Surfer.Core.LegacyLogic
{
    public static class modCom24Info
    {
        public static string getBassDeviceName(int device)
        {
            try
            {
                BASS_DEVICEINFO i = new BASS_DEVICEINFO();
                
                if (Bass.BASS_GetDeviceInfo(device, i))
                {
                    return i.name;
                }
                
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("SETTINGS - ERR", $"Settings getBassDeviceName: {ex.GetHashCode()}  {ex.Message}  {ex.StackTrace}");
                return string.Empty;
            }
        }

        public static string getBassRecordDeviceName(int device)
        {
            try
            {
                BASS_DEVICEINFO i = new BASS_DEVICEINFO();
                
                if (Bass.BASS_RecordGetDeviceInfo(device, i))
                {
                    return i.name;
                }
                
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("SETTINGS - ERR", $"Settings getBassRecordDeviceName: {ex.GetHashCode()}  {ex.Message}  {ex.StackTrace}");
                return string.Empty;
            }
        }

        public static string getBassDeviceName_Asio(int device)
        {
            try
            {
                BASS_ASIO_DEVICEINFO i = new BASS_ASIO_DEVICEINFO();
                
                if (BassAsio.BASS_ASIO_GetDeviceInfo(device, i))
                {
                    return i.name;
                }
                
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("SETTINGS - ERR", $"Settings getBassDeviceName_Asio: {ex.GetHashCode()}  {ex.Message}  {ex.StackTrace}");
                return string.Empty;
            }
        }

        public static string getBassActiveStatus(int handle)
        {
            try
            {
                BASSActive status = Bass.BASS_ChannelIsActive(handle);
                
                switch (status)
                {
                    case BASSActive.BASS_ACTIVE_STOPPED:
                        return "stopped";
                    case BASSActive.BASS_ACTIVE_PLAYING:
                        return "playing";
                    case BASSActive.BASS_ACTIVE_PAUSED:
                        return "paused";
                    case BASSActive.BASS_ACTIVE_STALLED:
                        return "stalled";
                    default:
                        return "-";
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("SETTINGS - ERR", $"Settings getBassActiveStatus: {ex.GetHashCode()}  {ex.Message}  {ex.StackTrace}");
                return "-";
            }
        }

        private static void ErrorLogWrite(string category, string message)
        {
            // Placeholder for error logging implementation
            System.Diagnostics.Debug.WriteLine($"[{category}] {message}");
        }
    }
}

