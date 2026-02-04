
using System;
using System.Runtime.InteropServices;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    public static class modComBrowseForFolderInitialPath
    {
        [DllImport("shell32.dll", CharSet = CharSet.Ansi)]
        private static extern IntPtr SHBrowseForFolder(ref BROWSEINFO lpBrowseInfo);

        [DllImport("shell32.dll", CharSet = CharSet.Ansi)]
        private static extern bool SHGetPathFromIDList(IntPtr pidl, StringBuilder pszPath);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("ole32.dll")]
        private static extern void CoTaskMemFree(IntPtr pv);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern IntPtr SendMessage(IntPtr hwnd, uint wMsg, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll", EntryPoint = "RtlMoveMemory")]
        private static extern void CopyMemory(IntPtr pDest, IntPtr pSource, int dwLength);

        [DllImport("kernel32.dll")]
        private static extern IntPtr LocalAlloc(uint uFlags, int uBytes);

        [DllImport("kernel32.dll")]
        private static extern IntPtr LocalFree(IntPtr hMem);

        private const int MAX_PATH = 260;
        private const uint BIF_RETURNONLYFSDIRS = 1;
        private const uint BIF_NEWDIALOGSTYLE = 0x40;
        private const uint BFFM_INITIALIZED = 1;
        private const uint BFFM_SELCHANGED = 2;
        private const uint BFFM_VALIDATEFAILED = 3;
        private const uint WM_USER = 0x400;
        private const uint BFFM_SETSTATUSTEXT = WM_USER + 100;
        private const uint BFFM_ENABLEOK = WM_USER + 101;
        private const uint BFFM_SETSELECTION = WM_USER + 102;
        private const uint LMEM_FIXED = 0x0;
        private const uint LMEM_ZEROINIT = 0x40;
        private const uint LPTR = LMEM_FIXED | LMEM_ZEROINIT;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
        private struct BROWSEINFO
        {
            public IntPtr hOwner;
            public IntPtr pidlRoot;
            [MarshalAs(UnmanagedType.LPStr)]
            public string pszDisplayName;
            [MarshalAs(UnmanagedType.LPStr)]
            public string lpszTitle;
            public uint ulFlags;
            public BrowseCallbackProc lpfn;
            public IntPtr lparam;
            public int iImage;
        }

        private delegate int BrowseCallbackProc(IntPtr hwnd, uint uMsg, IntPtr lparam, IntPtr lpData);

        public static string GetFolder(string title, string start, bool newfolder)
        {
            try
            {
                BROWSEINFO BI = new BROWSEINFO();
                IntPtr pidl = IntPtr.Zero;
                IntPtr lpSelPath = IntPtr.Zero;

                BI.hOwner = GetForegroundWindow();
                BI.pidlRoot = IntPtr.Zero;
                BI.lpszTitle = title;
                BI.lpfn = BrowseCallbackProcStr;
                BI.ulFlags = BIF_RETURNONLYFSDIRS;
                if (newfolder)
                {
                    BI.ulFlags = BIF_RETURNONLYFSDIRS | BIF_NEWDIALOGSTYLE;
                }

                byte[] startBytes = Encoding.Default.GetBytes(start + "\0");
                lpSelPath = LocalAlloc(LPTR, startBytes.Length);
                Marshal.Copy(startBytes, 0, lpSelPath, startBytes.Length);
                BI.lparam = lpSelPath;

                pidl = SHBrowseForFolder(ref BI);

                if (pidl != IntPtr.Zero)
                {
                    StringBuilder spath = new StringBuilder(MAX_PATH);
                    if (SHGetPathFromIDList(pidl, spath))
                    {
                        string result = spath.ToString();
                        int nullIndex = result.IndexOf('\0');
                        if (nullIndex >= 0)
                        {
                            result = result.Substring(0, nullIndex);
                        }
                        CoTaskMemFree(pidl);
                        LocalFree(lpSelPath);
                        return result;
                    }
                    CoTaskMemFree(pidl);
                }

                LocalFree(lpSelPath);
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"GetFolder: {ex.Message}");
                return string.Empty;
            }
        }

        private static int BrowseCallbackProcStr(IntPtr hwnd, uint uMsg, IntPtr lparam, IntPtr lpData)
        {
            try
            {
                StringBuilder spath = new StringBuilder(MAX_PATH);

                switch (uMsg)
                {
                    case BFFM_INITIALIZED:
                        SendMessage(hwnd, BFFM_SETSELECTION, new IntPtr(1), lpData);
                        break;
                    case BFFM_SELCHANGED:
                        if (SHGetPathFromIDList(lparam, spath))
                        {
                            string result = spath.ToString();
                            int nullIndex = result.IndexOf('\0');
                            if (nullIndex >= 0)
                            {
                                result = result.Substring(0, nullIndex);
                            }
                        }
                        break;
                }

                return 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"BrowseCallbackProcStr: {ex.Message}");
                return 0;
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            System.Diagnostics.Debug.WriteLine($"[{level}] {message}");
        }
    }
}

