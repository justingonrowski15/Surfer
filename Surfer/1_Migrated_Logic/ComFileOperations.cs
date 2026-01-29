
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Auto)]
    internal struct SHFILEOPSTRUCT
    {
        public IntPtr hwnd;
        public uint wFunc;
        [MarshalAs(UnmanagedType.LPTStr)]
        public string pFrom;
        [MarshalAs(UnmanagedType.LPTStr)]
        public string pTo;
        public ushort fFlags;
        public int fAnyOperationsAborted;
        public IntPtr hNameMappings;
        public IntPtr lpszProgressTitle;
    }

    public static class ComFileOperations
    {
        [DllImport("shell32.dll", CharSet = CharSet.Auto)]
        private static extern int SHFileOperation(ref SHFILEOPSTRUCT lpFileOp);

        public const uint FO_COPY = 0x2;
        public const uint FO_DELETE = 0x3;
        public const uint FO_MOVE = 0x1;
        public const uint FO_RENAME = 0x4;
        public const ushort FOF_ALLOWUNDO = 0x40;
        public const ushort FOF_SILENT = 0x4;
        public const ushort FOF_NOCONFIRMATION = 0x10;
        public const ushort FOF_RENAMEONCOLLISION = 0x8;
        public const ushort FOF_NOCONFIRMMKDIR = 0x200;
        public const ushort FOF_FILESONLY = 0x80;
        public const ushort FOF_CREATEPROGRESSDLG = 0x0;
        public const ushort FOF_MULTIDESTFILES = 0x1;
        public const ushort FOF_CONFIRMMOUSE = 0x2;
        public const ushort FOF_WANTMAPPINGHANDLE = 0x20;
        public const ushort FOF_SIMPLEPROGRESS = 0x100;

        public static bool CopyFileWindowsWay(string sourceFile, string destinationFile)
        {
            try
            {
                SHFILEOPSTRUCT typFileOperation = new SHFILEOPSTRUCT
                {
                    hwnd = IntPtr.Zero,
                    wFunc = FO_COPY,
                    pFrom = sourceFile + "\0\0",
                    pTo = destinationFile + "\0\0",
                    fFlags = FOF_CREATEPROGRESSDLG | FOF_ALLOWUNDO
                };

                int lngReturn = SHFileOperation(ref typFileOperation);

                if (lngReturn != 0 || typFileOperation.fAnyOperationsAborted != 0)
                {
                    ErrorLogWrite("ERR", $"CopyFileWindowsWay: source: {sourceFile}  target: {destinationFile}");
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CopyFileWindowsWay: {ex.GetHashCode()}  {ex.Message}");
                return false;
            }
        }

        public static void CopyFileWindowsWayNoConfirm(string sourceFile, string destinationFile)
        {
            try
            {
                SHFILEOPSTRUCT typFileOperation = new SHFILEOPSTRUCT
                {
                    hwnd = IntPtr.Zero,
                    wFunc = FO_COPY,
                    pFrom = sourceFile + "\0\0",
                    pTo = destinationFile + "\0\0",
                    fFlags = FOF_CREATEPROGRESSDLG | FOF_ALLOWUNDO | FOF_NOCONFIRMATION
                };

                int lngReturn = SHFileOperation(ref typFileOperation);

                if (lngReturn != 0 || typFileOperation.fAnyOperationsAborted != 0)
                {
                    ErrorLogWrite("ERR", $"CopyFileWindowsWayNoConfirm: source: {sourceFile}  target: {destinationFile}");
                    return;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CopyFileWindowsWayNoConfirm: {ex.GetHashCode()}  {ex.Message}");
            }
        }

        public static void CopyFileSilentWindows(string sourceFile, string destinationFile)
        {
            try
            {
                SHFILEOPSTRUCT typFileOperation = new SHFILEOPSTRUCT
                {
                    hwnd = IntPtr.Zero,
                    wFunc = FO_COPY,
                    pFrom = sourceFile + "\0\0",
                    pTo = destinationFile + "\0\0",
                    fFlags = FOF_SILENT | FOF_ALLOWUNDO | FOF_NOCONFIRMATION
                };

                int lngReturn = SHFileOperation(ref typFileOperation);

                if (lngReturn != 0 || typFileOperation.fAnyOperationsAborted != 0)
                {
                    return;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CopyFileSilentWindows: {ex.GetHashCode()}  {ex.Message}");
            }
        }

        public static int DeleteFileToRecycleBin(string fileName)
        {
            try
            {
                SHFILEOPSTRUCT fop = new SHFILEOPSTRUCT
                {
                    wFunc = FO_DELETE,
                    pFrom = fileName + "\0\0",
                    fFlags = FOF_ALLOWUNDO | FOF_NOCONFIRMATION
                };

                int i = SHFileOperation(ref fop);

                return i;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"DeleteFileToRecycleBin: {ex.GetHashCode()}  {ex.Message}");
                return -1;
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder - implementáció a központi error logging modulban
        }
    }
}

