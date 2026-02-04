
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modTranslucent
    {
        public const int LWA_COLORKEY = 1;
        public const int LWA_ALPHA = 2;
        public const int LWA_BOTH = 3;
        public const int WS_EX_LAYERED = 0x80000;
        public const int GWL_EXSTYLE = -20;

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SetLayeredWindowAttributes(IntPtr hwnd, uint color, byte x, int alpha);

        [DllImport("user32.dll", EntryPoint = "SetWindowLongA", SetLastError = true)]
        public static extern int SetWindowLong(IntPtr hwnd, int nIndex, int dwNewLong);

        [DllImport("user32.dll", EntryPoint = "GetWindowLongA", SetLastError = true)]
        public static extern int GetWindowLong(IntPtr hwnd, int nIndex);

        public static void SetTranslucent(IntPtr ThehWnd, int nTrans)
        {
            try
            {
                // SetWindowLong and SetLayeredWindowAttributes are API functions, see MSDN for details
                int attrib = GetWindowLong(ThehWnd, GWL_EXSTYLE);
                SetWindowLong(ThehWnd, GWL_EXSTYLE, attrib | WS_EX_LAYERED);
                SetLayeredWindowAttributes(ThehWnd, RGB(255, 255, 0), (byte)nTrans, LWA_ALPHA);
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show($"{ex.Message} Source : {ex.Source}");
            }
        }

        private static uint RGB(byte r, byte g, byte b)
        {
            return (uint)(r | (g << 8) | (b << 16));
        }
    }
}

