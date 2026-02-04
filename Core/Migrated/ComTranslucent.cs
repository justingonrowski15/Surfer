
using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace Surfer.Core.LegacyLogic
{
    public static class modComTranslucent
    {
        public const int LWA_COLORKEY = 1;
        public const int LWA_ALPHA = 2;
        public const int LWA_BOTH = 3;
        public const int WS_EX_LAYERED = 0x80000;
        public const int GWL_EXSTYLE = -20;

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetLayeredWindowAttributes(IntPtr hwnd, int color, byte x, int alpha);

        [DllImport("user32.dll", EntryPoint = "SetWindowLongA", SetLastError = true)]
        private static extern int SetWindowLong(IntPtr hwnd, int nIndex, int dwNewLong);

        [DllImport("user32.dll", EntryPoint = "GetWindowLongA", SetLastError = true)]
        private static extern int GetWindowLong(IntPtr hwnd, int nIndex);

        public static void SetTranslucent(IntPtr ThehWnd, int nTrans)
        {
            try
            {
                int attrib = GetWindowLong(ThehWnd, GWL_EXSTYLE);
                SetWindowLong(ThehWnd, GWL_EXSTYLE, attrib | WS_EX_LAYERED);
                SetLayeredWindowAttributes(ThehWnd, ColorToRGB(255, 255, 0), (byte)nTrans, LWA_ALPHA);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + " Source : " + ex.Source);
            }
        }

        private static int ColorToRGB(int r, int g, int b)
        {
            return r | (g << 8) | (b << 16);
        }
    }
}

