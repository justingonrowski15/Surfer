
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modComFileIsOpen
    {
        // Determine whether a file is already open or not
        [DllImport("kernel32.dll", EntryPoint = "_lopen", SetLastError = true)]
        private static extern int lOpen(string lpPathName, int iReadWrite);

        [DllImport("kernel32.dll", EntryPoint = "_lclose", SetLastError = true)]
        private static extern int lClose(int hFile);

        public static bool IsFileAlreadyOpen(string FileName)
        {
            int hFile;
            int lastErr;
            
            // Initialize file handle and error variable.
            hFile = -1;
            lastErr = 0;
            
            // Open for for read and exclusive sharing.
            hFile = lOpen(FileName, 0x10);
            
            // If we couldn't open the file, get the last error.
            if (hFile == -1)
            {
                lastErr = Marshal.GetLastWin32Error();
            }
            else
            {
                // Make sure we close the file on success.
                lClose(hFile);
            }
            
            // Check for sharing violation error.
            return (hFile == -1) && (lastErr == 32);
        }
    }
}

