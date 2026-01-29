
using System;
using System.Runtime.InteropServices;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    public static class modComSetings2
    {
        [DllImport("shfolder.dll", CharSet = CharSet.Auto)]
        private static extern int SHGetFolderPath(
            IntPtr hwndOwner,
            int nFolder,
            IntPtr hToken,
            int dwReserved,
            StringBuilder lpszPath);

        private const int CSIDL_COMMON_APPDATA = 0x23;
        private const int CSIDL_COMMON_DOCUMENTS = 0x2E;

        public static string strGetCommonAppDataPath()
        {
            StringBuilder strPath = new StringBuilder(512);
            SHGetFolderPath(IntPtr.Zero, CSIDL_COMMON_APPDATA, IntPtr.Zero, 0, strPath);
            
            string result = strPath.ToString();
            int nullIndex = result.IndexOf('\0');
            if (nullIndex >= 0)
            {
                result = result.Substring(0, nullIndex);
            }

            return result;
        }

        public static string strGetCommonDocumentsPath()
        {
            StringBuilder strPath = new StringBuilder(512);
            SHGetFolderPath(IntPtr.Zero, CSIDL_COMMON_DOCUMENTS, IntPtr.Zero, 0, strPath);
            
            string result = strPath.ToString();
            int nullIndex = result.IndexOf('\0');
            if (nullIndex >= 0)
            {
                result = result.Substring(0, nullIndex);
            }

            return result;
        }
    }
}

