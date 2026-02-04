
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    // BASSWASAPI beta C# module
    // Copyright (c) 2009-2011 Un4seen Developments Ltd.
    //
    // See the BASSWASAPI.CHM file for more detailed documentation

    public static class modCom24Wasapi
    {
        // Additional error codes returned by BASS_ErrorGetCode
        public const int BASS_ERROR_BUSY = 46;        // the device is busy
        public const int BASS_ERROR_WASAPI = 5000;    // no WASAPI

        // Device info structure
        [StructLayout(LayoutKind.Sequential)]
        public struct BASS_WASAPI_DEVICEINFO
        {
            public IntPtr name;
            public IntPtr id;
            public int type;
            public int flags;
            public float minperiod;
            public float defperiod;
            public int mixfreq;
            public int mixchans;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct BASS_WASAPI_INFO
        {
            public int initflags;
            public int freq;
            public int chans;
            public int format;
            public int buflen;
            public float volmax;
            public float volmin;
            public float volstep;
        }

        // BASS_WASAPI_DEVICEINFO "type"
        public const int BASS_WASAPI_TYPE_NETWORKDEVICE = 0;
        public const int BASS_WASAPI_TYPE_SPEAKERS = 1;
        public const int BASS_WASAPI_TYPE_LINELEVEL = 2;
        public const int BASS_WASAPI_TYPE_HEADPHONES = 3;
        public const int BASS_WASAPI_TYPE_MICROPHONE = 4;
        public const int BASS_WASAPI_TYPE_HEADSET = 5;
        public const int BASS_WASAPI_TYPE_HANDSET = 6;
        public const int BASS_WASAPI_TYPE_DIGITAL = 7;
        public const int BASS_WASAPI_TYPE_SPDIF = 8;
        public const int BASS_WASAPI_TYPE_HDMI = 9;
        public const int BASS_WASAPI_TYPE_UNKNOWN = 10;

        // BASS_WASAPI_DEVICEINFO flags
        public const int BASS_DEVICE_ENABLED = 1;
        public const int BASS_DEVICE_DEFAULT = 2;
        public const int BASS_DEVICE_INIT = 4;
        public const int BASS_DEVICE_LOOPBACK = 8;
        public const int BASS_DEVICE_INPUT = 16;

        // BASS_WASAPI_Init flags
        public const int BASS_WASAPI_EXCLUSIVE = 1;
        public const int BASS_WASAPI_AUTOFORMAT = 2;
        public const int BASS_WASAPI_BUFFER = 4;

        // BASS_WASAPI_INFO "format"
        public const int BASS_WASAPI_FORMAT_FLOAT = 0;
        public const int BASS_WASAPI_FORMAT_8BIT = 1;
        public const int BASS_WASAPI_FORMAT_16BIT = 2;
        public const int BASS_WASAPI_FORMAT_24BIT = 3;
        public const int BASS_WASAPI_FORMAT_32BIT = 4;

        // Device notifications
        public const int BASS_WASAPI_NOTIFY_ENABLED = 0;
        public const int BASS_WASAPI_NOTIFY_DISABLED = 1;
        public const int BASS_WASAPI_NOTIFY_DEFOUTPUT = 2;
        public const int BASS_WASAPI_NOTIFY_DEFINPUT = 3;

        // Delegates for callbacks
        public delegate int WASAPIPROC(IntPtr buffer, int length, IntPtr user);
        public delegate void WASAPINOTIFYPROC(int notify, int device, IntPtr user);

        // DLL imports
        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_GetVersion")]
        public static extern int BASS_WASAPI_GetVersion();

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_SetNotify")]
        public static extern int BASS_WASAPI_SetNotify(WASAPINOTIFYPROC proc, IntPtr user);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_GetDeviceInfo")]
        public static extern int BASS_WASAPI_GetDeviceInfo(int device, ref BASS_WASAPI_DEVICEINFO info);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_GetDeviceLevel")]
        public static extern float BASS_WASAPI_GetDeviceLevel(int device, int chan);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_SetDevice")]
        public static extern int BASS_WASAPI_SetDevice(int device);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_GetDevice")]
        public static extern int BASS_WASAPI_GetDevice();

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_CheckFormat")]
        public static extern int BASS_WASAPI_CheckFormat(int device, int freq, int chans, int flags);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_Init")]
        public static extern int BASS_WASAPI_Init(int device, int freq, int chans, int flags, float buffer, float period, WASAPIPROC proc, IntPtr user);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_Free")]
        public static extern int BASS_WASAPI_Free();

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_GetInfo")]
        public static extern int BASS_WASAPI_GetInfo(ref BASS_WASAPI_INFO info);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_GetCPU")]
        public static extern float BASS_WASAPI_GetCPU();

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_Lock")]
        public static extern int BASS_WASAPI_Lock(int lockParam);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_Start")]
        public static extern int BASS_WASAPI_Start();

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_Stop")]
        public static extern int BASS_WASAPI_Stop(int reset);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_IsStarted")]
        public static extern int BASS_WASAPI_IsStarted();

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_SetVolume")]
        public static extern int BASS_WASAPI_SetVolume(int linear, float volume);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_GetVolume")]
        public static extern float BASS_WASAPI_GetVolume(int linear);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_SetMute")]
        public static extern int BASS_WASAPI_SetMute(int mute);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_GetMute")]
        public static extern int BASS_WASAPI_GetMute();

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_PutData")]
        public static extern int BASS_WASAPI_PutData(IntPtr buffer, int length);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_GetData")]
        public static extern int BASS_WASAPI_GetData(IntPtr buffer, int length);

        [DllImport("basswasapi.dll", EntryPoint = "BASS_WASAPI_GetLevel")]
        public static extern int BASS_WASAPI_GetLevel();
    }
}

