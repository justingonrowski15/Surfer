
using System;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modPlayerScreen
    {
        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int x1;
            public int y1;
            public int x2;
            public int y2;
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetDesktopWindow();

        [DllImport("user32.dll")]
        private static extern int GetWindowRect(IntPtr hwnd, ref RECT rectangle);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern int ChangeDisplaySettingsA(ref DEVMODE lpDevMode, int dwFlags);

        [DllImport("user32.dll", CharSet = CharSet.Ansi)]
        private static extern bool EnumDisplaySettingsA(IntPtr lpszDeviceName, int iModeNum, ref DEVMODE lpDevMode);

        private const int DM_PELSWIDTH = 0x80000;
        private const int DM_PELSHEIGHT = 0x100000;
        private const int CCFORMNAME = 32;
        private const int CCDEVICENAME = 32;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
        private struct DEVMODE
        {
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = CCDEVICENAME)]
            public string dmDeviceName;
            public short dmSpecVersion;
            public short dmDriverVersion;
            public short dmSize;
            public short dmDriverExtra;
            public int dmFields;
            public short dmOrientation;
            public short dmPaperSize;
            public short dmPaperLength;
            public short dmPaperWidth;
            public short dmScale;
            public short dmCopies;
            public short dmDefaultSource;
            public short dmPrintQuality;
            public short dmColor;
            public short dmDuplex;
            public short dmYResolution;
            public short dmTTOption;
            public short dmCollate;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = CCFORMNAME)]
            public string dmFormName;
            public short dmUnusedPadding;
            public int dmBitsPerPel;
            public int dmPelsWidth;
            public int dmPelsHeight;
            public int dmDisplayFlags;
            public int dmDisplayFrequency;
        }

        public static int scrWidth;
        public static int scrWidthNormal;
        public static int scrHeight;
        public static int assistantLeft;
        public static int assistantWidth;
        public static int assistantHeight;

        public static void Change_Resolution(int iWidth, int iHeight)
        {
            try
            {
                DEVMODE DevM = new DEVMODE();
                bool a;
                int i = 0;

                do
                {
                    a = EnumDisplaySettingsA(IntPtr.Zero, i, ref DevM);
                    i++;
                } while (a);

                DevM.dmFields = DM_PELSWIDTH | DM_PELSHEIGHT;
                DevM.dmPelsWidth = iWidth;
                DevM.dmPelsHeight = iHeight;

                int b = ChangeDisplaySettingsA(ref DevM, 0);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Change_Resolution: " + ex.Message);
            }
        }

        public static string GetScreenResolutionPlayer()
        {
            try
            {
                RECT R = new RECT();
                IntPtr hwnd = GetDesktopWindow();
                int RetVal = GetWindowRect(hwnd, ref R);

                int origWidth = R.x2 - R.x1;
                int origHeight = R.y2 - R.y1;

                scrWidth = origWidth;
                scrHeight = origHeight;

                return origWidth + "x" + origHeight;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GetScreenResolutionPlayer: " + ex.Message);
                return string.Empty;
            }
        }

        public static void GetScreenResolution_SetForm(object frm)
        {
            try
            {
                RECT R = new RECT();
                IntPtr hwnd = GetDesktopWindow();
                int RetVal = GetWindowRect(hwnd, ref R);
                int newWidth = R.x2 - R.x1;
                int newHeight = R.y2 - R.y1;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GetScreenResolution_SetForm: " + ex.Message);
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
        }
    }
}

