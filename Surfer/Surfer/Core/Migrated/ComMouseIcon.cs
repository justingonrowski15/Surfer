
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modComMouseIcon
    {
        public const int IDC_APPSTARTING = 32650;
        public const int IDC_HAND = 32649;
        public const int IDC_ARROW = 32512;
        public const int IDC_CROSS = 32515;
        public const int IDC_IBEAM = 32513;
        public const int IDC_ICON = 32641;
        public const int IDC_NO = 32648;
        public const int IDC_SIZE = 32640;
        public const int IDC_SIZEALL = 32646;
        public const int IDC_SIZENESW = 32643;
        public const int IDC_SIZENS = 32645;
        public const int IDC_SIZENWSE = 32642;
        public const int IDC_SIZEWE = 32644;
        public const int IDC_UPARROW = 32516;
        public const int IDC_WAIT = 32514;

        public static bool mouseIsHand;

        [DllImport("user32.dll", EntryPoint = "LoadCursorA", CharSet = CharSet.Ansi)]
        private static extern IntPtr LoadCursorLong(IntPtr hInstance, int lpCursorName);

        [DllImport("user32.dll")]
        private static extern IntPtr SetCursor(IntPtr hCursor);

        public static IntPtr SetMouseCursor(int CursorType)
        {
            IntPtr hCursor = IntPtr.Zero;
            
            try
            {
                hCursor = LoadCursorLong(IntPtr.Zero, CursorType);
                hCursor = SetCursor(hCursor);
            }
            catch
            {
            }
            
            return hCursor;
        }
    }
}

