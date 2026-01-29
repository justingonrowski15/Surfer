
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
    public struct NOTIFYICONDATA
    {
        public int cbSize;
        public IntPtr hwnd;
        public int uId;
        public int uFlags;
        public int uCallBackMessage;
        public IntPtr hIcon;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 64)]
        public string szTip;
    }

    public static class modComSystray
    {
        public const int NIM_ADD = 0x0;
        public const int NIM_MODIFY = 0x1;
        public const int NIM_DELETE = 0x2;
        public const int NIF_MESSAGE = 0x1;
        public const int NIF_ICON = 0x2;
        public const int NIF_TIP = 0x4;
        public const int WM_MOUSEMOVE = 0x200;
        public const int WM_LBUTTONDOWN = 0x201;
        public const int WM_LBUTTONUP = 0x202;
        public const int WM_LBUTTONDBLCLK = 0x203;
        public const int WM_RBUTTONDOWN = 0x204;
        public const int WM_RBUTTONUP = 0x205;
        public const int WM_RBUTTONDBLCLK = 0x206;

        [DllImport("user32.dll")]
        public static extern int SetForegroundWindow(IntPtr hwnd);

        [DllImport("shell32.dll", CharSet = CharSet.Ansi)]
        public static extern bool Shell_NotifyIcon(int dwMessage, ref NOTIFYICONDATA pnid);

        public static NOTIFYICONDATA nid;
    }
}

