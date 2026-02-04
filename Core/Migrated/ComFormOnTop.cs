
using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace Surfer.Core.LegacyLogic
{
    public static class modComFormOnTop
    {
        // on top
        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

        private const uint SWP_NOACTIVATE = 0x10;
        private const uint SWP_NOMOVE = 0x2;
        private const uint SWP_NOSIZE = 0x1;
        private static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);
        private static readonly IntPtr HWND_NOTOPMOST = new IntPtr(-2);

        public static void OnTop(Form frm)
        {
            try
            {
                SetWindowPos(frm.Handle, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOACTIVATE | SWP_NOMOVE | SWP_NOSIZE);
            }
            catch
            {
                // On Error Resume Next
            }
        }

        public static void NotOnTop(Form frm)
        {
            try
            {
                SetWindowPos(frm.Handle, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOACTIVATE | SWP_NOMOVE | SWP_NOSIZE);
            }
            catch
            {
                // On Error Resume Next
            }
        }

        public static void SetThisFormPosition(Form frm, int formTop, int formLeft, int formWidth, int formHeight)
        {
            try
            {
                frm.Left = formLeft;
                frm.Top = formTop;
                frm.Width = formWidth;
                frm.Height = formHeight;
            }
            catch
            {
                // On Error Resume Next
            }
        }
    }
}

