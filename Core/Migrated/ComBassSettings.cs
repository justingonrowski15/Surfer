
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modComBassSettings
    {
        public static int bassShowSettings;

        // Returns - DirectX version
        public static byte GetDXver()
        {
            BASS_INFO bi = new BASS_INFO();
            BASS_GetInfo(ref bi);
            return bi.dsver;
        }

        public static string GetDriver()
        {
            BASS_INFO bi = new BASS_INFO();
            BASS_GetInfo(ref bi);
            return bi.driver;
        }

        public static bool GetEax()
        {
            BASS_INFO bi = new BASS_INFO();
            BASS_GetInfo(ref bi);
            return bi.eax;
        }

        public static int GetFlags()
        {
            BASS_INFO bi = new BASS_INFO();
            BASS_GetInfo(ref bi);
            return bi.flags;
        }

        public static byte GetFreq()
        {
            BASS_INFO bi = new BASS_INFO();
            BASS_GetInfo(ref bi);
            return bi.freq;
        }

        public static int GetHwSize()
        {
            BASS_INFO bi = new BASS_INFO();
            BASS_GetInfo(ref bi);
            return bi.hwsize;
        }

        public static int GetHwfree()
        {
            BASS_INFO bi = new BASS_INFO();
            BASS_GetInfo(ref bi);
            return bi.hwfree;
        }

        public static int GetMinRate()
        {
            BASS_INFO bi = new BASS_INFO();
            BASS_GetInfo(ref bi);
            return bi.minrate;
        }

        public static int GetMaxRate()
        {
            BASS_INFO bi = new BASS_INFO();
            BASS_GetInfo(ref bi);
            return bi.minrate;
        }

        public static int GetMinBuffer()
        {
            BASS_INFO bi = new BASS_INFO();
            BASS_GetInfo(ref bi);
            return bi.minbuf;
        }

        public static int GetLatency()
        {
            BASS_INFO bi = new BASS_INFO();
            BASS_GetInfo(ref bi);
            return bi.latency;
        }

        public static int GetFreeSamples()
        {
            BASS_INFO bi = new BASS_INFO();
            BASS_GetInfo(ref bi);
            return bi.freesam;
        }

        [DllImport("bass.dll", CharSet = CharSet.Auto)]
        private static extern bool BASS_GetInfo(ref BASS_INFO info);

        [StructLayout(LayoutKind.Sequential)]
        private struct BASS_INFO
        {
            public int flags;
            public int hwsize;
            public int hwfree;
            public int freesam;
            public int free3d;
            public int minrate;
            public int maxrate;
            public bool eax;
            public int minbuf;
            public byte dsver;
            public int latency;
            public byte freq;
            public int speakers;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)]
            public string driver;
        }
    }
}

