
using System;
using System.Runtime.InteropServices;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    public static class modComKillApps
    {
        private delegate int EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern int EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

        private const uint WM_CLOSE = 0x0010;
        private const uint WM_QUIT = 0x0012;

        private static string Target = string.Empty;

        private static int EnumCallback(IntPtr app_hWnd, IntPtr param)
        {
            StringBuilder Buf = new StringBuilder(256);
            string title;
            int length;

            length = GetWindowText(app_hWnd, Buf, Buf.Capacity);
            title = Buf.ToString().Substring(0, length);

            if (title.Contains(Target))
            {
                SendMessage(app_hWnd, WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
            }

            return 1;
        }

        public static void TerminateTask(string app_name)
        {
            Target = app_name;
            EnumWindows(EnumCallback, IntPtr.Zero);
        }
    }
}

