
using System;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace Surfer.Core.LegacyLogic
{
    ////////////////////////////////////////////////////////////////////
    // Copyright ©1996-2009 VBnet, Randy Birch, All Rights Reserved.
    // Some pages may also contain other copyrights by the author.
    ////////////////////////////////////////////////////////////////////
    // Distribution: You can freely use this code in your own
    //               applications, but you may not reproduce
    //               or publish this code on any web site,
    //               online service, or distribute as source
    //               on any media without express permission.
    ////////////////////////////////////////////////////////////////////

    public static class modComFileInUse
    {
        private const uint GENERIC_READ = 0x80000000;
        private const int INVALID_HANDLE_VALUE = -1;
        private const int OPEN_EXISTING = 3;
        private const int FILE_ATTRIBUTE_NORMAL = 0x80;
        private const int MAX_PATH = 260;

        // Enum containing values representing
        // the status of the file
        private enum IsFileResults
        {
            FILE_IN_USE = -1,           // True
            FILE_FREE = 0,              // False
            FILE_DOESNT_EXIST = -999    // arbitrary number, other than 0 or -1
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct FILETIME
        {
            public int dwLowDateTime;
            public int dwHighDateTime;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
        private struct WIN32_FIND_DATA
        {
            public int dwFileAttributes;
            public FILETIME ftCreationTime;
            public FILETIME ftLastAccessTime;
            public FILETIME ftLastWriteTime;
            public int nFileSizeHigh;
            public int nFileSizeLow;
            public int dwReserved0;
            public int dwReserved1;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = MAX_PATH)]
            public string cFileName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 14)]
            public string cAlternate;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern IntPtr CreateFileA(
            string lpFileName,
            uint dwDesiredAccess,
            int dwShareMode,
            int lpSecurityAttributes,
            int dwCreationDisposition,
            int dwFlagsAndAttributes,
            int hTemplateFile);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CloseHandle(IntPtr hFile);

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern IntPtr FindFirstFileA(
            string lpFileName,
            out WIN32_FIND_DATA lpFindFileData);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool FindClose(IntPtr hFindFile);

        public static bool checkThisFile(string fileName)
        {
            try
            {
                IsFileResults bResult = IsFileInUse(fileName);

                switch (bResult)
                {
                    case IsFileResults.FILE_IN_USE:
                        return false;
                    case IsFileResults.FILE_FREE:
                        return true;
                    case IsFileResults.FILE_DOESNT_EXIST:
                        return false;
                    default:
                        return false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"checkThisFile: {ex.GetType().Name} {ex.Message}");
                return false;
            }
        }

        private static IsFileResults IsFileInUse(string sFile)
        {
            try
            {
                if (FileExists(sFile))
                {
                    // note that FILE_ATTRIBUTE_NORMAL (&H80) has
                    // a different value than VB's constant vbNormal (0)!
                    IntPtr hFile = CreateFileA(
                        sFile,
                        GENERIC_READ,
                        0,
                        0,
                        OPEN_EXISTING,
                        FILE_ATTRIBUTE_NORMAL,
                        0);

                    // this will evaluate to either
                    // -1 (FILE_IN_USE) or 0 (FILE_FREE)
                    IsFileResults result = hFile.ToInt32() == INVALID_HANDLE_VALUE 
                        ? IsFileResults.FILE_IN_USE 
                        : IsFileResults.FILE_FREE;

                    if (hFile != IntPtr.Zero && hFile.ToInt32() != INVALID_HANDLE_VALUE)
                    {
                        CloseHandle(hFile);
                    }

                    return result;
                }
                else
                {
                    // the value of FILE_DOESNT_EXIST in the Enum
                    // is arbitrary, as long as it's not 0 or -1
                    return IsFileResults.FILE_DOESNT_EXIST;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"IsFileInUse: {ex.GetType().Name} {ex.Message}");
                return IsFileResults.FILE_DOESNT_EXIST;
            }
        }

        private static bool FileExists(string sSource)
        {
            try
            {
                WIN32_FIND_DATA WFD;
                IntPtr hFile = FindFirstFileA(sSource, out WFD);
                bool exists = hFile.ToInt32() != INVALID_HANDLE_VALUE;

                if (hFile != IntPtr.Zero && hFile.ToInt32() != INVALID_HANDLE_VALUE)
                {
                    FindClose(hFile);
                }

                return exists;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"FileExists: {ex.GetType().Name} {ex.Message}");
                return false;
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
            System.Diagnostics.Debug.WriteLine($"[{level}] {message}");
        }
    }
}

