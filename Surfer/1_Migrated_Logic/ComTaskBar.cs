
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modComTaskBar
    {
        [DllImport("user32.dll", EntryPoint = "GetWindowLongA", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern int GetWindowLong(IntPtr hwnd, int nIndex);

        [DllImport("user32.dll", EntryPoint = "SetWindowLongA", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern int SetWindowLong(IntPtr hwnd, int nIndex, int dwNewLong);

        private const int GWL_EXSTYLE = -20;
        private const int WS_EX_APPWINDOW = 0x40000;

        public static void PlaceOnTaskBar(IntPtr hwnd, bool bFlag)
        {
            // hWnd  - handle of the window
            // bFlag - True  - Show    on  Task Bar
            //         False - Remove from Task Bar

            int lRetVal;

            // Get the current style bits
            lRetVal = GetWindowLong(hwnd, GWL_EXSTYLE);

            if (bFlag)
            {
                // Modify the style bits to show on the task bar
                lRetVal = lRetVal | WS_EX_APPWINDOW;
            }
            else
            {
                // Modify the style bits to delete from the task bar
                lRetVal = lRetVal & ~WS_EX_APPWINDOW;
            }

            // Set the new style bits
            lRetVal = SetWindowLong(hwnd, GWL_EXSTYLE, lRetVal);
        }
    }
}

