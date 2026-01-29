
using System;
using System.Runtime.InteropServices;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComFlexScroll
    {
        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern IntPtr CallWindowProc(
            IntPtr lpPrevWndFunc,
            IntPtr hWnd,
            uint Msg,
            IntPtr wParam,
            IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern IntPtr SetWindowLong(
            IntPtr hWnd,
            int nIndex,
            IntPtr dwNewLong);

        public const int MK_CONTROL = 0x8;
        public const int MK_LBUTTON = 0x1;
        public const int MK_RBUTTON = 0x2;
        public const int MK_MBUTTON = 0x10;
        public const int MK_SHIFT = 0x4;
        private const int GWL_WNDPROC = -4;
        private const uint WM_MOUSEWHEEL = 0x20A;

        private static IntPtr LocalHwnd;
        private static IntPtr LocalPrevWndProc;
        private static IMouseWheelHandler MyForm;
        private static WndProcDelegate WndProcDelegateInstance;

        private delegate IntPtr WndProcDelegate(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);

        private static IntPtr WindowProc(IntPtr Lwnd, uint Lmsg, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                int MouseKeys;
                int Rotation;
                int Xpos;
                int Ypos;

                if (Lmsg == WM_MOUSEWHEEL)
                {
                    MouseKeys = (int)wParam & 65535;
                    Rotation = (int)((long)wParam / 65536);
                    Xpos = (int)lParam & 65535;
                    Ypos = (int)((long)lParam / 65536);
                    MyForm?.MouseWheel(MouseKeys, Rotation, Xpos, Ypos);
                }
                return CallWindowProc(LocalPrevWndProc, Lwnd, Lmsg, wParam, lParam);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Player WindowProc: " + ex.Message);
                return CallWindowProc(LocalPrevWndProc, Lwnd, Lmsg, wParam, lParam);
            }
        }

        public static void WheelHook(IMouseWheelHandler PassedForm, IntPtr formHandle)
        {
            try
            {
                MyForm = PassedForm;
                LocalHwnd = formHandle;
                WndProcDelegateInstance = new WndProcDelegate(WindowProc);
                LocalPrevWndProc = SetWindowLong(LocalHwnd, GWL_WNDPROC, Marshal.GetFunctionPointerForDelegate(WndProcDelegateInstance));
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Player WheelHook: " + ex.Message);
            }
        }

        public static void WheelUnHook()
        {
            try
            {
                IntPtr WorkFlag;

                if (LocalHwnd != IntPtr.Zero && LocalPrevWndProc != IntPtr.Zero)
                {
                    WorkFlag = SetWindowLong(LocalHwnd, GWL_WNDPROC, LocalPrevWndProc);
                }
                MyForm = null;
                WndProcDelegateInstance = null;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Player WheelUnHook: " + ex.Message);
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder - implementáció máshol található
            System.Diagnostics.Debug.WriteLine($"{level}: {message}");
        }
    }

    public interface IMouseWheelHandler
    {
        void MouseWheel(int mouseKeys, int rotation, int xpos, int ypos);
    }
}

