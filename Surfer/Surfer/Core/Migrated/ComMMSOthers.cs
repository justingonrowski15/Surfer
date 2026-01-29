
using System;
using System.Runtime.InteropServices;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    public static class modComMMSOthers
    {
        public const int VOLUME_FLAT = 0;
        public const int VOLUME_SLIDING = 1;

        public const int GWL_STYLE = -16;
        public const int ES_NUMBER = 0x2000;

        [DllImport("shell32.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        public static extern bool SHGetSpecialFolderPathA(
            IntPtr hWnd,
            StringBuilder lpszPath,
            int nFolder,
            bool fCreate);

        public const int CSIDL_PERSONAL = 5;

        [StructLayout(LayoutKind.Sequential)]
        public struct ConvertPOINTAPI
        {
            public int xy;
        }

        public const int PS_SOLID = 0;
    }
}

