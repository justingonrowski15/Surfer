
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    // BASSenc 2.3 C# API, (c) 2003-2007 Ian Luck.
    // Requires BASS - available @ www.un4seen.com
    // See the BASSENC.CHM file for detailed documentation

    public static class BASSenc
    {
        // Additional error codes returned by BASS_ErrorGetCode
        public const int BASS_ERROR_ACM_CANCEL = 2000;  // ACM codec selection cancelled
        public const int BASS_ERROR_CAST_DENIED = 2100; // access denied (invalid password)

        // Additional config options
        public const int BASS_CONFIG_ENCODE_PRIORITY = 0x10300;      // encoder DSP priority
        public const int BASS_CONFIG_ENCODE_CAST_TIMEOUT = 0x10310;  // cast timeout

        // BASS_Encode_Start flags
        public const int BASS_ENCODE_NOHEAD = 1;        // do NOT send a WAV header to the encoder
        public const int BASS_ENCODE_FP_8BIT = 2;       // convert floating-point sample data to 8-bit integer
        public const int BASS_ENCODE_FP_16BIT = 4;      // convert floating-point sample data to 16-bit integer
        public const int BASS_ENCODE_FP_24BIT = 6;      // convert floating-point sample data to 24-bit integer
        public const int BASS_ENCODE_BIGEND = 16;       // big-endian sample data
        public const int BASS_ENCODE_PAUSE = 32;        // start encoding paused
        public const int BASS_ENCODE_PCM = 64;          // write PCM sample data (no encoder)
        public const int BASS_ENCODE_AUTOFREE = 0x40000; // free the encoder when the channel is freed

        // BASS_Encode_GetACMFormat flags
        public const int BASS_ACM_DEFAULT = 1;  // use the format as default selection
        public const int BASS_ACM_RATE = 2;     // only list formats with same sample rate as the source channel
        public const int BASS_ACM_CHANS = 4;    // only list formats with same number of channels (eg. mono/stereo)
        public const int BASS_ACM_SUGGEST = 8;  // suggest a format (HIWORD=format tag)

        // BASS_Encode_CastInit content MIME types
        public const string BASS_ENCODE_TYPE_MP3 = "audio/mpeg";
        public const string BASS_ENCODE_TYPE_OGG = "application/ogg";
        public const string BASS_ENCODE_TYPE_AAC = "audio/aacp";

        // Encoder notifications
        public const int BASS_ENCODE_NOTIFY_ENCODER = 1;        // encoder died
        public const int BASS_ENCODE_NOTIFY_CAST = 2;           // cast server connection died
        public const int BASS_ENCODE_NOTIFY_CAST_TIMEOUT = 3;   // cast timeout

        // BASS_Encode_CastGetStats types
        public const int BASS_ENCODE_STATS_SHOUT = 0;    // Shoutcast stats
        public const int BASS_ENCODE_STATS_ICE = 1;      // Icecast mount-point stats
        public const int BASS_ENCODE_STATS_ICESERV = 2;  // Icecast server stats

        // Encoding callback function delegate
        public delegate void ENCODEPROC(int handle, int channel, IntPtr buffer, int length, IntPtr user);

        // Encoder death notification callback function delegate
        public delegate void ENCODENOTIFYPROC(int handle, int status, IntPtr user);

        [DllImport("bassenc.dll", CharSet = CharSet.Ansi)]
        public static extern int BASS_Encode_Start(int chan, string cmdline, int flags, IntPtr proc, IntPtr user);

        [DllImport("bassenc.dll")]
        public static extern int BASS_Encode_IsActive(int chan);

        [DllImport("bassenc.dll")]
        public static extern int BASS_Encode_Stop(int chan);

        [DllImport("bassenc.dll")]
        public static extern int BASS_Encode_SetPaused(int chan, int paused);

        [DllImport("bassenc.dll")]
        public static extern int BASS_Encode_Write(int handle, IntPtr buffer, int length);

        [DllImport("bassenc.dll")]
        public static extern int BASS_Encode_SetNotify(int handle, IntPtr proc, IntPtr user);

        [DllImport("bassenc.dll")]
        public static extern int BASS_Encode_SetChannel(int handle, int channel);

        [DllImport("bassenc.dll")]
        public static extern int BASS_Encode_GetChannel(int handle);

        [DllImport("bassenc.dll", CharSet = CharSet.Ansi)]
        public static extern int BASS_Encode_GetACMFormat(int chan, IntPtr form, int formlen, string title, int flags);

        [DllImport("bassenc.dll")]
        public static extern int BASS_Encode_StartACM(int chan, IntPtr form, int flags, IntPtr proc, IntPtr user);

        [DllImport("bassenc.dll", CharSet = CharSet.Ansi)]
        public static extern int BASS_Encode_StartACMFile(int chan, IntPtr form, int flags, string filename);

        [DllImport("bassenc.dll", CharSet = CharSet.Ansi)]
        public static extern int BASS_Encode_CastInit(int handle, string server, string pass, string content, string name, string url, string genre, string desc, string headers, int bitrate, int pub);

        [DllImport("bassenc.dll", CharSet = CharSet.Ansi)]
        public static extern int BASS_Encode_CastSetTitle(int handle, string title);

        [DllImport("bassenc.dll", CharSet = CharSet.Ansi)]
        public static extern int BASS_Encode_CastGetStats(int handle, int stype, string pass);
    }
}

