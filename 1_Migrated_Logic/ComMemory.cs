
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential)]
    public struct MEMORYSTATUS
    {
        public uint dwLength;
        public uint dwMemoryLoad;
        public uint dwTotalPhys;
        public uint dwAvailPhys;
        public uint dwTotalPageFile;
        public uint dwAvailPageFile;
        public uint dwTotalVirtual;
        public uint dwAvailVirtual;
    }

    public static class modComMemory
    {
        public static MEMORYSTATUS MemStat;
        public static long initMemory;
        public static long nowMemory;

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern void GlobalMemoryStatus(ref MEMORYSTATUS lpBuffer);

        public static void GetMemory()
        {
            try
            {
                GlobalMemoryStatus(ref MemStat);
            }
            catch
            {
                // On Error Resume Next behavior
            }
        }
    }
}

