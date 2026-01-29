
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    // BASSASIO 1.0 C# module
    // Copyright (c) 2005-2009 Un4seen Developments Ltd.
    //
    // See the BASSASIO.CHM file for more detailed documentation

    public static class BassAsio24
    {
        private const string BASSASIO_DLL = "bassasio.dll";

        public const int BASSASIOVERSION = 0x100; // API version

        // error codes returned by BASS_ASIO_ErrorGetCode
        public const int BASS_OK = 0;                 // all is OK
        public const int BASS_ERROR_DRIVER = 3;       // can't find a free/valid driver
        public const int BASS_ERROR_FORMAT = 6;       // unsupported sample format
        public const int BASS_ERROR_INIT = 8;         // BASS_ASIO_Init has not been successfully called
        public const int BASS_ERROR_START = 9;        // BASS_ASIO_Start has/hasn't been called
        public const int BASS_ERROR_ALREADY = 14;     // already initialized/started
        public const int BASS_ERROR_NOCHAN = 18;      // no channels are enabled
        public const int BASS_ERROR_ILLPARAM = 20;    // an illegal parameter was specified
        public const int BASS_ERROR_DEVICE = 23;      // illegal device number
        public const int BASS_ERROR_NOTAVAIL = 37;    // not available
        public const int BASS_ERROR_UNKNOWN = -1;     // some other mystery error

        // device info structure
        [StructLayout(LayoutKind.Sequential)]
        public struct BASS_ASIO_DEVICEINFO
        {
            public IntPtr name;          // description
            public IntPtr driver;        // driver
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
        public struct BASS_ASIO_INFO
        {
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
            public string name_;         // driver name
            public int Version;          // driver version
            public int inputs;           // number of inputs
            public int outputs;          // number of outputs
            public int bufmin;           // minimum buffer length
            public int bufmax;           // maximum buffer length
            public int bufpref;          // preferred/default buffer length
            public int bufgran;          // buffer length granularity
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
        public struct BASS_ASIO_CHANNELINFO
        {
            public int group;
            public int format_;          // sample format (BASS_ASIO_FORMAT_xxx)
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
            public string name_;         // channel name
        }

        // sample formats
        public const int BASS_ASIO_FORMAT_16BIT = 16; // 16-bit integer
        public const int BASS_ASIO_FORMAT_24BIT = 17; // 24-bit integer
        public const int BASS_ASIO_FORMAT_32BIT = 18; // 32-bit integer
        public const int BASS_ASIO_FORMAT_FLOAT = 19; // 32-bit floating-point

        // BASS_ASIO_ChannelReset flags
        public const int BASS_ASIO_RESET_ENABLE = 1;  // disable channel
        public const int BASS_ASIO_RESET_JOIN = 2;    // unjoin channel
        public const int BASS_ASIO_RESET_PAUSE = 4;   // unpause channel
        public const int BASS_ASIO_RESET_FORMAT = 8;  // reset sample format to native format
        public const int BASS_ASIO_RESET_RATE = 16;   // reset sample rate to device rate
        public const int BASS_ASIO_RESET_VOLUME = 32; // reset volume to 1.0

        // BASS_ASIO_ChannelIsActive return values
        public const int BASS_ASIO_ACTIVE_DISABLED = 0;
        public const int BASS_ASIO_ACTIVE_ENABLED = 1;
        public const int BASS_ASIO_ACTIVE_PAUSED = 2;

        // driver notifications
        public const int BASS_ASIO_NOTIFY_RATE = 1;   // sample rate change
        public const int BASS_ASIO_NOTIFY_RESET = 2;  // reset (reinitialization) request

        // Delegate definitions for callbacks
        public delegate int ASIOPROC(int input_, int channel, IntPtr buffer, int length, IntPtr user);
        public delegate int ASIONOTIFYPROC(int notify, IntPtr user);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_GetVersion")]
        public static extern int BASS_ASIO_GetVersion();

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ErrorGetCode")]
        public static extern int BASS_ASIO_ErrorGetCode();

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_GetDeviceInfo")]
        public static extern int BASS_ASIO_GetDeviceInfo(int device, ref BASS_ASIO_DEVICEINFO info);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_SetDevice")]
        public static extern int BASS_ASIO_SetDevice(int device);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_GetDevice")]
        public static extern int BASS_ASIO_GetDevice();

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_Init")]
        public static extern int BASS_ASIO_Init(int device);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_Free")]
        public static extern int BASS_ASIO_Free();

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_SetNotify")]
        public static extern int BASS_ASIO_SetNotify(ASIONOTIFYPROC proc, IntPtr user);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ControlPanel")]
        public static extern int BASS_ASIO_ControlPanel();

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_GetInfo")]
        public static extern int BASS_ASIO_GetInfo(ref BASS_ASIO_INFO info);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_SetRate")]
        public static extern int BASS_ASIO_SetRate(double rate_);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_GetRate")]
        public static extern double BASS_ASIO_GetRate();

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_Start")]
        public static extern int BASS_ASIO_Start(int buflen);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_Stop")]
        public static extern int BASS_ASIO_Stop();

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_IsStarted")]
        public static extern int BASS_ASIO_IsStarted();

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_GetLatency")]
        public static extern int BASS_ASIO_GetLatency(int input_);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_GetCPU")]
        public static extern float BASS_ASIO_GetCPU();

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_Monitor")]
        public static extern int BASS_ASIO_Monitor(int input_, int output_, int gain, int state, int pan);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelGetInfo")]
        public static extern int BASS_ASIO_ChannelGetInfo(int input_, int channel, ref BASS_ASIO_CHANNELINFO info);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelReset")]
        public static extern int BASS_ASIO_ChannelReset(int input_, int channel, int flags);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelEnable")]
        public static extern int BASS_ASIO_ChannelEnable(int input_, int channel, ASIOPROC proc, IntPtr user);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelEnableMirror")]
        public static extern int BASS_ASIO_ChannelEnableMirror(int channel, int input2, int channel2);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelJoin")]
        public static extern int BASS_ASIO_ChannelJoin(int input_, int channel, int channel2);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelPause")]
        public static extern int BASS_ASIO_ChannelPause(int input_, int channel);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelIsActive")]
        public static extern int BASS_ASIO_ChannelIsActive(int input_, int channel);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelSetFormat")]
        public static extern int BASS_ASIO_ChannelSetFormat(int input_, int channel, int format_);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelGetFormat")]
        public static extern int BASS_ASIO_ChannelGetFormat(int input_, int channel);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelSetRate")]
        public static extern int BASS_ASIO_ChannelSetRate(int input_, int channel, double rate_);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelGetRate")]
        public static extern double BASS_ASIO_ChannelGetRate(int input_, int channel);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelSetVolume")]
        public static extern int BASS_ASIO_ChannelSetVolume(int input_, int channel, float volume);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelGetVolume")]
        public static extern float BASS_ASIO_ChannelGetVolume(int input_, int channel);

        [DllImport(BASSASIO_DLL, EntryPoint = "BASS_ASIO_ChannelGetLevel")]
        public static extern float BASS_ASIO_ChannelGetLevel(int input_, int channel);
    }
}

