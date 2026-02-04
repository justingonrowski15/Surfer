
using System;
using System.Runtime.InteropServices;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential)]
    public struct BrowseInfo
    {
        public IntPtr hwndOwner;
        public IntPtr pIDLRoot;
        public IntPtr pszDisplayName;
        public IntPtr lpszTitle;
        public uint ulFlags;
        public IntPtr lpfnCallback;
        public IntPtr lparam;
        public int iImage;
    }

    public static class modComFolderBrowse
    {
        public const uint BIF_RETURNONLYFSDIRS = 1;
        public const int MAX_PATH = 260;

        [DllImport("ole32.dll")]
        public static extern void CoTaskMemFree(IntPtr hMem);

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi)]
        public static extern IntPtr lstrcat(string lpString1, string lpString2);

        [DllImport("shell32.dll")]
        public static extern IntPtr SHBrowseForFolder(ref BrowseInfo lpbi);

        [DllImport("shell32.dll", CharSet = CharSet.Ansi)]
        public static extern bool SHGetPathFromIDList(IntPtr pidList, StringBuilder lpBuffer);

        public static string BrowseForFolder(IntPtr hwndOwner, string sPrompt)
        {
            try
            {
                int iNull;
                IntPtr lpIDList;
                bool lResult;
                string sPath = string.Empty;
                BrowseInfo udtBI = new BrowseInfo();

                udtBI.hwndOwner = hwndOwner;
                udtBI.lpszTitle = Marshal.StringToHGlobalAnsi(sPrompt);
                udtBI.ulFlags = BIF_RETURNONLYFSDIRS;

                lpIDList = SHBrowseForFolder(ref udtBI);

                if (lpIDList != IntPtr.Zero)
                {
                    StringBuilder pathBuilder = new StringBuilder(MAX_PATH);
                    lResult = SHGetPathFromIDList(lpIDList, pathBuilder);
                    CoTaskMemFree(lpIDList);
                    
                    sPath = pathBuilder.ToString();
                    iNull = sPath.IndexOf('\0');
                    if (iNull >= 0)
                    {
                        sPath = sPath.Substring(0, iNull);
                    }
                }

                if (udtBI.lpszTitle != IntPtr.Zero)
                {
                    Marshal.FreeHGlobal(udtBI.lpszTitle);
                }

                return sPath;
            }
            catch
            {
                return string.Empty;
            }
        }
    }
}

