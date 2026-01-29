
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDiscSpace
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct LARGE_INTEGER
        {
            public int lowpart;
            public int highpart;
        }

        [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Ansi, EntryPoint = "GetDiskFreeSpaceExA")]
        private static extern int GetDiskFreeSpaceEx(
            string lpRootPathName,
            out LARGE_INTEGER lpFreeBytesAvailableToCaller,
            out LARGE_INTEGER lpTotalNumberOfBytes,
            out LARGE_INTEGER lpTotalNumberOfFreeBytes);

        private static double CLargeInt(int Lo, int Hi)
        {
            // This function converts the LARGE_INTEGER data type to a double
            
            double dblLo;
            double dblHi;
            
            if (Lo < 0)
            {
                dblLo = Math.Pow(2, 32) + Lo;
            }
            else
            {
                dblLo = Lo;
            }
            
            if (Hi < 0)
            {
                dblHi = Math.Pow(2, 32) + Hi;
            }
            else
            {
                dblHi = Hi;
            }
            
            return dblLo + dblHi * Math.Pow(2, 32);
        }

        public static DiskSpaceResult GetDiskSpace(string diskName)
        {
            try
            {
                LARGE_INTEGER liAvailable;
                LARGE_INTEGER liTotal;
                LARGE_INTEGER liFree;
                
                // Determine the Available Space, Total Size and Free Space of a drive
                int lResult = GetDiskFreeSpaceEx(diskName, out liAvailable, out liTotal, out liFree);
                
                // Convert the return values from LARGE_INTEGER to doubles
                double dblAvailable = CLargeInt(liAvailable.lowpart, liAvailable.highpart);
                double dblTotal = CLargeInt(liTotal.lowpart, liTotal.highpart);
                double dblFree = CLargeInt(liFree.lowpart, liFree.highpart);
                
                double totalGB = dblTotal / Math.Pow(1024, 3);
                double freeGB = dblFree / Math.Pow(1024, 3);
                double freePercent = dblFree / dblTotal;
                
                return new DiskSpaceResult
                {
                    TotalBytes = dblTotal,
                    FreeBytes = dblFree,
                    AvailableBytes = dblAvailable,
                    TotalGB = totalGB,
                    FreeGB = freeGB,
                    FreePercent = freePercent,
                    IsLowSpace = freePercent < 0.1
                };
            }
            catch
            {
                return new DiskSpaceResult();
            }
        }
    }

    public class DiskSpaceResult
    {
        public double TotalBytes { get; set; }
        public double FreeBytes { get; set; }
        public double AvailableBytes { get; set; }
        public double TotalGB { get; set; }
        public double FreeGB { get; set; }
        public double FreePercent { get; set; }
        public bool IsLowSpace { get; set; }
    }
}

